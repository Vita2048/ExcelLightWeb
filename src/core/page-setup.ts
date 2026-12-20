import type { CellExtent, SheetDocument } from './workbook';

export type PageOrientation = 'portrait' | 'landscape';

export type PaperSizeCode =
  | 'letter'
  | 'tabloid'
  | 'legal'
  | 'executive'
  | 'a3'
  | 'a4'
  | 'a5'
  | 'b4'
  | 'b5';

export interface PaperSizeSpec {
  readonly code: PaperSizeCode;
  readonly ooxmlCode: number;
  readonly label: string;
  readonly dimensionsLabel: string;
  readonly widthInches: number;
  readonly heightInches: number;
}

export interface PageMargins {
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
  readonly header: number;
  readonly footer: number;
}

export type MarginPresetId = 'normal' | 'wide' | 'narrow';

export interface MarginPreset {
  readonly id: MarginPresetId;
  readonly label: string;
  readonly margins: PageMargins;
  readonly detail: string;
}

export type PageScaleMode =
  | { readonly kind: 'percent'; readonly percent: number }
  | { readonly kind: 'fitTo'; readonly width: number; readonly height: number };

export interface AxisSpan {
  readonly start: number;
  readonly end: number;
}

export interface PrintTitles {
  readonly repeatRows?: AxisSpan;
  readonly repeatColumns?: AxisSpan;
}

export interface HeaderFooterSection {
  readonly left?: string;
  readonly center?: string;
  readonly right?: string;
}

export interface PageHeaderFooter {
  readonly differentOddEven?: boolean;
  readonly differentFirst?: boolean;
  readonly oddHeader?: HeaderFooterSection;
  readonly oddFooter?: HeaderFooterSection;
  readonly evenHeader?: HeaderFooterSection;
  readonly evenFooter?: HeaderFooterSection;
  readonly firstHeader?: HeaderFooterSection;
  readonly firstFooter?: HeaderFooterSection;
}

export type PageOrder = 'downThenOver' | 'overThenDown';

export interface PageSheetOptions {
  readonly printGridlines?: boolean;
  readonly printHeadings?: boolean;
  readonly centerHorizontally?: boolean;
  readonly centerVertically?: boolean;
  readonly pageOrder?: PageOrder;
  readonly blackAndWhite?: boolean;
}

export interface SheetPageSetup {
  readonly orientation?: PageOrientation;
  readonly paperSize?: PaperSizeCode;
  readonly margins?: PageMargins;
  readonly scaleMode?: PageScaleMode;
  readonly printArea?: CellExtent;
  readonly printTitles?: PrintTitles;
  readonly rowBreaks?: readonly number[];
  readonly colBreaks?: readonly number[];
  readonly headerFooter?: PageHeaderFooter;
  readonly sheetOptions?: PageSheetOptions;
}

export interface ResolvedSheetPageSetup {
  readonly orientation: PageOrientation;
  readonly paperSize: PaperSizeCode;
  readonly margins: PageMargins;
  readonly scaleMode: PageScaleMode;
  readonly printArea?: CellExtent;
  readonly printTitles?: PrintTitles;
  readonly rowBreaks: readonly number[];
  readonly colBreaks: readonly number[];
  readonly headerFooter?: PageHeaderFooter;
  readonly sheetOptions: Required<PageSheetOptions>;
}

export const pageSetupLimits = Object.freeze({
  minScale: 10,
  maxScale: 400,
  maxFitPages: 99,
  maxMarginInches: 10,
  maxManualBreaks: 1023,
  maxHeaderFooterLength: 255,
  defaultRowHeightPx: 26,
  defaultColumnWidthPx: 96,
  pixelsPerInch: 96,
});

export const paperSizes: readonly PaperSizeSpec[] = Object.freeze([
  { code: 'letter', ooxmlCode: 1, label: 'Letter', dimensionsLabel: '8.5" × 11"', widthInches: 8.5, heightInches: 11 },
  { code: 'tabloid', ooxmlCode: 3, label: 'Tabloid', dimensionsLabel: '11" × 17"', widthInches: 11, heightInches: 17 },
  { code: 'legal', ooxmlCode: 5, label: 'Legal', dimensionsLabel: '8.5" × 14"', widthInches: 8.5, heightInches: 14 },
  { code: 'executive', ooxmlCode: 7, label: 'Executive', dimensionsLabel: '7.25" × 10.5"', widthInches: 7.25, heightInches: 10.5 },
  { code: 'a3', ooxmlCode: 8, label: 'A3', dimensionsLabel: '11.69" × 16.54"', widthInches: 11.69, heightInches: 16.54 },
  { code: 'a4', ooxmlCode: 9, label: 'A4', dimensionsLabel: '8.27" × 11.69"', widthInches: 8.27, heightInches: 11.69 },
  { code: 'a5', ooxmlCode: 11, label: 'A5', dimensionsLabel: '5.83" × 8.27"', widthInches: 5.83, heightInches: 8.27 },
  { code: 'b4', ooxmlCode: 12, label: 'B4 (JIS)', dimensionsLabel: '10.12" × 14.33"', widthInches: 10.12, heightInches: 14.33 },
  { code: 'b5', ooxmlCode: 13, label: 'B5 (JIS)', dimensionsLabel: '7.17" × 10.12"', widthInches: 7.17, heightInches: 10.12 },
]);

export const paperSizeCodes: ReadonlySet<PaperSizeCode> = new Set(paperSizes.map(p => p.code));

export function getPaperSizeSpec(code: PaperSizeCode): PaperSizeSpec {
  return paperSizes.find(p => p.code === code) ?? paperSizes[0]!;
}

export const marginPresets: readonly MarginPreset[] = Object.freeze([
  {
    id: 'normal',
    label: 'Normal',
    margins: Object.freeze({ top: 0.75, bottom: 0.75, left: 0.7, right: 0.7, header: 0.3, footer: 0.3 }),
    detail: 'Top: 0.75" Bottom: 0.75" Left: 0.7" Right: 0.7"',
  },
  {
    id: 'wide',
    label: 'Wide',
    margins: Object.freeze({ top: 1, bottom: 1, left: 1, right: 1, header: 0.5, footer: 0.5 }),
    detail: 'Top: 1" Bottom: 1" Left: 1" Right: 1"',
  },
  {
    id: 'narrow',
    label: 'Narrow',
    margins: Object.freeze({ top: 0.75, bottom: 0.75, left: 0.25, right: 0.25, header: 0.3, footer: 0.3 }),
    detail: 'Top: 0.75" Bottom: 0.75" Left: 0.25" Right: 0.25"',
  },
]);

export const defaultPageMargins: PageMargins = marginPresets[0]!.margins;

export const defaultPageSheetOptions: Required<PageSheetOptions> = Object.freeze({
  printGridlines: false,
  printHeadings: false,
  centerHorizontally: false,
  centerVertically: false,
  pageOrder: 'downThenOver',
  blackAndWhite: false,
});

export const defaultPageSetup: ResolvedSheetPageSetup = Object.freeze({
  orientation: 'portrait',
  paperSize: 'letter',
  margins: defaultPageMargins,
  scaleMode: Object.freeze({ kind: 'percent' as const, percent: 100 }),
  rowBreaks: Object.freeze([]),
  colBreaks: Object.freeze([]),
  sheetOptions: defaultPageSheetOptions,
});

export const headerFooterTokens = Object.freeze([
  { token: '&[Page]', label: 'Page Number' },
  { token: '&[Pages]', label: 'Number of Pages' },
  { token: '&[Date]', label: 'Current Date' },
  { token: '&[Time]', label: 'Current Time' },
  { token: '&[Tab]', label: 'Sheet Name' },
  { token: '&[File]', label: 'File Name' },
] as const);

export interface HeaderFooterContext {
  readonly page: number;
  readonly pages: number;
  readonly tabName: string;
  readonly fileName?: string;
  readonly date?: Date;
}

export function expandHeaderFooterText(raw: string, ctx: HeaderFooterContext): string {
  if (!raw) return '';
  const now = ctx.date ?? new Date();
  const dateText = now.toLocaleDateString();
  const timeText = now.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  return raw
    .replaceAll('&[Page]', String(ctx.page))
    .replaceAll('&[Pages]', String(ctx.pages))
    .replaceAll('&[Date]', dateText)
    .replaceAll('&[Time]', timeText)
    .replaceAll('&[Tab]', ctx.tabName)
    .replaceAll('&[File]', ctx.fileName ?? '');
}

export function sameMargins(a: PageMargins, b: PageMargins): boolean {
  const eps = 1e-6;
  return Math.abs(a.top - b.top) < eps &&
    Math.abs(a.bottom - b.bottom) < eps &&
    Math.abs(a.left - b.left) < eps &&
    Math.abs(a.right - b.right) < eps &&
    Math.abs(a.header - b.header) < eps &&
    Math.abs(a.footer - b.footer) < eps;
}

export function matchingMarginPreset(margins: PageMargins): MarginPresetId | undefined {
  for (const preset of marginPresets) {
    if (sameMargins(margins, preset.margins)) return preset.id;
  }
  return undefined;
}

export function resolvePageSetup(setup?: SheetPageSetup): ResolvedSheetPageSetup {
  return {
    orientation: setup?.orientation ?? defaultPageSetup.orientation,
    paperSize: setup?.paperSize ?? defaultPageSetup.paperSize,
    margins: setup?.margins ?? defaultPageMargins,
    scaleMode: setup?.scaleMode ?? defaultPageSetup.scaleMode,
    ...(setup?.printArea ? { printArea: setup.printArea } : {}),
    ...(setup?.printTitles ? { printTitles: setup.printTitles } : {}),
    rowBreaks: setup?.rowBreaks ?? [],
    colBreaks: setup?.colBreaks ?? [],
    ...(setup?.headerFooter ? { headerFooter: setup.headerFooter } : {}),
    sheetOptions: {
      printGridlines: setup?.sheetOptions?.printGridlines ?? false,
      printHeadings: setup?.sheetOptions?.printHeadings ?? false,
      centerHorizontally: setup?.sheetOptions?.centerHorizontally ?? false,
      centerVertically: setup?.sheetOptions?.centerVertically ?? false,
      pageOrder: setup?.sheetOptions?.pageOrder ?? 'downThenOver',
      blackAndWhite: setup?.sheetOptions?.blackAndWhite ?? false,
    },
  };
}

function normalizeHeaderFooterSection(section?: HeaderFooterSection): HeaderFooterSection | undefined {
  if (!section) return undefined;
  const left = section.left !== undefined && section.left.length > 0 ? section.left : undefined;
  const center = section.center !== undefined && section.center.length > 0 ? section.center : undefined;
  const right = section.right !== undefined && section.right.length > 0 ? section.right : undefined;
  if (left === undefined && center === undefined && right === undefined) return undefined;
  return {
    ...(left !== undefined ? { left } : {}),
    ...(center !== undefined ? { center } : {}),
    ...(right !== undefined ? { right } : {}),
  };
}

function normalizeHeaderFooter(hf?: PageHeaderFooter): PageHeaderFooter | undefined {
  if (!hf) return undefined;
  const oddHeader = normalizeHeaderFooterSection(hf.oddHeader);
  const oddFooter = normalizeHeaderFooterSection(hf.oddFooter);
  const evenHeader = normalizeHeaderFooterSection(hf.evenHeader);
  const evenFooter = normalizeHeaderFooterSection(hf.evenFooter);
  const firstHeader = normalizeHeaderFooterSection(hf.firstHeader);
  const firstFooter = normalizeHeaderFooterSection(hf.firstFooter);
  const differentOddEven = hf.differentOddEven ? true : undefined;
  const differentFirst = hf.differentFirst ? true : undefined;
  if (
    !differentOddEven && !differentFirst &&
    !oddHeader && !oddFooter && !evenHeader && !evenFooter && !firstHeader && !firstFooter
  ) {
    return undefined;
  }
  return {
    ...(differentOddEven ? { differentOddEven } : {}),
    ...(differentFirst ? { differentFirst } : {}),
    ...(oddHeader ? { oddHeader } : {}),
    ...(oddFooter ? { oddFooter } : {}),
    ...(evenHeader ? { evenHeader } : {}),
    ...(evenFooter ? { evenFooter } : {}),
    ...(firstHeader ? { firstHeader } : {}),
    ...(firstFooter ? { firstFooter } : {}),
  };
}

/**
 * Strip default values from a SheetPageSetup so unmodified sheets keep `pageSetup: undefined`.
 */
export function normalizePageSetup(setup?: SheetPageSetup): SheetPageSetup | undefined {
  if (!setup) return undefined;
  const orientation = setup.orientation && setup.orientation !== 'portrait' ? setup.orientation : undefined;
  const paperSize = setup.paperSize && setup.paperSize !== 'letter' ? setup.paperSize : undefined;
  const margins = setup.margins && !sameMargins(setup.margins, defaultPageMargins)
    ? {
        top: setup.margins.top,
        bottom: setup.margins.bottom,
        left: setup.margins.left,
        right: setup.margins.right,
        header: setup.margins.header,
        footer: setup.margins.footer,
      }
    : undefined;
  const scaleMode = setup.scaleMode &&
    !(setup.scaleMode.kind === 'percent' && setup.scaleMode.percent === 100) &&
    !(setup.scaleMode.kind === 'fitTo' && setup.scaleMode.width === 0 && setup.scaleMode.height === 0)
    ? setup.scaleMode
    : undefined;
  const printArea = setup.printArea
    ? {
        row: setup.printArea.row,
        column: setup.printArea.column,
        rows: setup.printArea.rows,
        columns: setup.printArea.columns,
      }
    : undefined;
  const repeatRows = setup.printTitles?.repeatRows;
  const repeatColumns = setup.printTitles?.repeatColumns;
  const printTitles = repeatRows || repeatColumns
    ? {
        ...(repeatRows ? { repeatRows: { start: repeatRows.start, end: repeatRows.end } } : {}),
        ...(repeatColumns ? { repeatColumns: { start: repeatColumns.start, end: repeatColumns.end } } : {}),
      }
    : undefined;
  const rowBreaks = setup.rowBreaks && setup.rowBreaks.length > 0
    ? [...new Set(setup.rowBreaks)].sort((a, b) => a - b)
    : undefined;
  const colBreaks = setup.colBreaks && setup.colBreaks.length > 0
    ? [...new Set(setup.colBreaks)].sort((a, b) => a - b)
    : undefined;
  const headerFooter = normalizeHeaderFooter(setup.headerFooter);
  const opts = setup.sheetOptions;
  const sheetOptions: PageSheetOptions | undefined = opts && (
    opts.printGridlines || opts.printHeadings || opts.centerHorizontally ||
    opts.centerVertically || (opts.pageOrder && opts.pageOrder !== 'downThenOver') || opts.blackAndWhite
  )
    ? {
        ...(opts.printGridlines ? { printGridlines: true } : {}),
        ...(opts.printHeadings ? { printHeadings: true } : {}),
        ...(opts.centerHorizontally ? { centerHorizontally: true } : {}),
        ...(opts.centerVertically ? { centerVertically: true } : {}),
        ...(opts.pageOrder && opts.pageOrder !== 'downThenOver' ? { pageOrder: opts.pageOrder } : {}),
        ...(opts.blackAndWhite ? { blackAndWhite: true } : {}),
      }
    : undefined;

  if (
    !orientation && !paperSize && !margins && !scaleMode && !printArea &&
    !printTitles && !rowBreaks && !colBreaks && !headerFooter && !sheetOptions
  ) {
    return undefined;
  }

  return {
    ...(orientation ? { orientation } : {}),
    ...(paperSize ? { paperSize } : {}),
    ...(margins ? { margins } : {}),
    ...(scaleMode ? { scaleMode } : {}),
    ...(printArea ? { printArea } : {}),
    ...(printTitles ? { printTitles } : {}),
    ...(rowBreaks ? { rowBreaks } : {}),
    ...(colBreaks ? { colBreaks } : {}),
    ...(headerFooter ? { headerFooter } : {}),
    ...(sheetOptions ? { sheetOptions } : {}),
  };
}

export interface PrintPageSpec {
  readonly pageNumber: number;
  readonly rowPageIndex: number;
  readonly colPageIndex: number;
  readonly extent: CellExtent;
  readonly repeatRows?: AxisSpan;
  readonly repeatColumns?: AxisSpan;
}

export interface SheetPagination {
  readonly printableArea: CellExtent;
  readonly paperWidthPx: number;
  readonly paperHeightPx: number;
  readonly contentWidthPx: number;
  readonly contentHeightPx: number;
  readonly scale: number;
  readonly pages: readonly PrintPageSpec[];
  readonly rowPageCount: number;
  readonly colPageCount: number;
  readonly autoRowBreaks: readonly number[];
  readonly autoColBreaks: readonly number[];
}

export interface PaginationOptions {
  readonly setupOverride?: SheetPageSetup;
  readonly rangeOverride?: CellExtent;
  readonly pixelsPerInch?: number;
}

function paperDimensionsPx(setup: ResolvedSheetPageSetup, ppi: number): { width: number; height: number } {
  const spec = getPaperSizeSpec(setup.paperSize);
  const wIn = setup.orientation === 'landscape' ? spec.heightInches : spec.widthInches;
  const hIn = setup.orientation === 'landscape' ? spec.widthInches : spec.heightInches;
  return { width: wIn * ppi, height: hIn * ppi };
}

function sheetUsedExtent(sheet: SheetDocument): CellExtent | undefined {
  let minRow = Infinity;
  let minCol = Infinity;
  let maxRow = 0;
  let maxCol = 0;

  for (const cell of sheet.cells) {
    const hasContent = cell.content.kind !== 'blank';
    const hasStyle = cell.style !== undefined;
    if (!hasContent && !hasStyle) continue;
    if (cell.row < minRow) minRow = cell.row;
    if (cell.column < minCol) minCol = cell.column;
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.column > maxCol) maxCol = cell.column;
  }

  for (const merge of sheet.merges) {
    const endRow = merge.row + merge.rows - 1;
    const endCol = merge.column + merge.columns - 1;
    if (merge.row < minRow) minRow = merge.row;
    if (merge.column < minCol) minCol = merge.column;
    if (endRow > maxRow) maxRow = endRow;
    if (endCol > maxCol) maxCol = endCol;
  }

  if (maxRow === 0 || maxCol === 0) return undefined;
  return {
    row: minRow,
    column: minCol,
    rows: maxRow - minRow + 1,
    columns: maxCol - minCol + 1,
  };
}

function buildSizeLookup(
  dims: readonly { readonly index: number; readonly size?: number; readonly hidden?: boolean }[],
  defaultSize: number,
): (index: number) => number {
  const map = new Map<number, { size?: number; hidden?: boolean }>();
  for (const dim of dims) {
    map.set(dim.index, dim);
  }
  return (index: number): number => {
    const entry = map.get(index);
    if (entry?.hidden) return 0;
    return entry?.size !== undefined ? entry.size : defaultSize;
  };
}

function partitionAxis(
  start: number,
  count: number,
  pageLimitPx: number,
  sizeAt: (index: number) => number,
  manualBreaks: readonly number[],
  repeatSpan?: AxisSpan,
): { bands: readonly AxisSpan[]; autoBreaks: readonly number[] } {
  const end = start + count - 1;
  const manualSet = new Set(manualBreaks.filter(b => b > start && b <= end));
  let repeatPx = 0;
  if (repeatSpan) {
    for (let i = repeatSpan.start; i <= repeatSpan.end; i++) {
      repeatPx += sizeAt(i);
    }
  }
  const effectiveLimit = Math.max(1, pageLimitPx);
  const bands: AxisSpan[] = [];
  const autoBreaks: number[] = [];

  let bandStart = start;
  let accumulated = 0;

  for (let i = start; i <= end; i++) {
    const isManual = i > bandStart && manualSet.has(i);
    if (isManual) {
      bands.push({ start: bandStart, end: i - 1 });
      bandStart = i;
      accumulated = 0;
    }

    const sz = sizeAt(i);
    const repeatOffset = (repeatSpan && bandStart > repeatSpan.end) ? repeatPx : 0;
    const available = Math.max(1, effectiveLimit - repeatOffset);

    if (i > bandStart && sz > 0 && accumulated + sz > available) {
      bands.push({ start: bandStart, end: i - 1 });
      autoBreaks.push(i);
      bandStart = i;
      accumulated = sz;
    } else {
      accumulated += sz;
    }
  }

  bands.push({ start: bandStart, end });
  return { bands, autoBreaks };
}

function sumRange(start: number, end: number, sizeAt: (index: number) => number): number {
  let total = 0;
  for (let i = start; i <= end; i++) total += sizeAt(i);
  return total;
}

/**
 * Pure pagination engine for worksheet print preview, Page Break Preview, and printing.
 */
export function computeSheetPagination(sheet: SheetDocument, options?: PaginationOptions): SheetPagination {
  const ppi = options?.pixelsPerInch ?? pageSetupLimits.pixelsPerInch;
  const setup = resolvePageSetup(options?.setupOverride ?? sheet.pageSetup);
  const { width: paperWidthPx, height: paperHeightPx } = paperDimensionsPx(setup, ppi);
  const contentWidthPx = Math.max(1, paperWidthPx - (setup.margins.left + setup.margins.right) * ppi);
  const contentHeightPx = Math.max(1, paperHeightPx - (setup.margins.top + setup.margins.bottom) * ppi);

  const printableArea: CellExtent = options?.rangeOverride
    ?? setup.printArea
    ?? sheetUsedExtent(sheet)
    ?? { row: 1, column: 1, rows: 1, columns: 1 };

  const defaultRowH = sheet.defaultRowHeight ?? pageSetupLimits.defaultRowHeightPx;
  const defaultColW = sheet.defaultColumnWidth ?? pageSetupLimits.defaultColumnWidthPx;
  const rowSizeAt = buildSizeLookup(sheet.rows, defaultRowH);
  const colSizeAt = buildSizeLookup(sheet.columns, defaultColW);

  const headingWidthPx = setup.sheetOptions.printHeadings ? 44 : 0;
  const headingHeightPx = setup.sheetOptions.printHeadings ? 24 : 0;

  let scale = 1;
  if (setup.scaleMode.kind === 'percent') {
    scale = Math.max(pageSetupLimits.minScale, Math.min(pageSetupLimits.maxScale, setup.scaleMode.percent)) / 100;
  } else {
    const totalW = sumRange(printableArea.column, printableArea.column + printableArea.columns - 1, colSizeAt) + headingWidthPx;
    const totalH = sumRange(printableArea.row, printableArea.row + printableArea.rows - 1, rowSizeAt) + headingHeightPx;
    let fitScale = 1;
    if (setup.scaleMode.width > 0 && totalW > 0) {
      const targetW = contentWidthPx * setup.scaleMode.width;
      fitScale = Math.min(fitScale, targetW / totalW);
    }
    if (setup.scaleMode.height > 0 && totalH > 0) {
      const targetH = contentHeightPx * setup.scaleMode.height;
      fitScale = Math.min(fitScale, targetH / totalH);
    }
    scale = Math.max(pageSetupLimits.minScale / 100, Math.min(1, fitScale));
  }

  const pageContentW = Math.max(1, contentWidthPx / scale - headingWidthPx);
  const pageContentH = Math.max(1, contentHeightPx / scale - headingHeightPx);

  const repeatRows = setup.printTitles?.repeatRows;
  const repeatColumns = setup.printTitles?.repeatColumns;

  const rowSplit = partitionAxis(
    printableArea.row,
    printableArea.rows,
    pageContentH,
    rowSizeAt,
    setup.rowBreaks,
    repeatRows,
  );
  const colSplit = partitionAxis(
    printableArea.column,
    printableArea.columns,
    pageContentW,
    colSizeAt,
    setup.colBreaks,
    repeatColumns,
  );

  const pages: PrintPageSpec[] = [];
  let pageNumber = 1;

  if (setup.sheetOptions.pageOrder === 'overThenDown') {
    for (let r = 0; r < rowSplit.bands.length; r++) {
      const rowBand = rowSplit.bands[r]!;
      for (let c = 0; c < colSplit.bands.length; c++) {
        const colBand = colSplit.bands[c]!;
        pages.push({
          pageNumber: pageNumber++,
          rowPageIndex: r,
          colPageIndex: c,
          extent: {
            row: rowBand.start,
            column: colBand.start,
            rows: rowBand.end - rowBand.start + 1,
            columns: colBand.end - colBand.start + 1,
          },
          ...(repeatRows && rowBand.start > repeatRows.end ? { repeatRows } : {}),
          ...(repeatColumns && colBand.start > repeatColumns.end ? { repeatColumns } : {}),
        });
      }
    }
  } else {
    for (let c = 0; c < colSplit.bands.length; c++) {
      const colBand = colSplit.bands[c]!;
      for (let r = 0; r < rowSplit.bands.length; r++) {
        const rowBand = rowSplit.bands[r]!;
        pages.push({
          pageNumber: pageNumber++,
          rowPageIndex: r,
          colPageIndex: c,
          extent: {
            row: rowBand.start,
            column: colBand.start,
            rows: rowBand.end - rowBand.start + 1,
            columns: colBand.end - colBand.start + 1,
          },
          ...(repeatRows && rowBand.start > repeatRows.end ? { repeatRows } : {}),
          ...(repeatColumns && colBand.start > repeatColumns.end ? { repeatColumns } : {}),
        });
      }
    }
  }

  return {
    printableArea,
    paperWidthPx,
    paperHeightPx,
    contentWidthPx,
    contentHeightPx,
    scale,
    pages,
    rowPageCount: rowSplit.bands.length,
    colPageCount: colSplit.bands.length,
    autoRowBreaks: rowSplit.autoBreaks,
    autoColBreaks: colSplit.autoBreaks,
  };
}
