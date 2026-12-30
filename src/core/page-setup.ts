import type { CellExtent, CellStyle, SheetDocument, WorkbookDocument } from './workbook';

export type PageOrientation = 'portrait' | 'landscape';
export type SheetViewMode = 'normal' | 'pageBreakPreview' | 'pageLayout';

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
  readonly scaleWithDoc?: boolean;
  readonly alignWithMargins?: boolean;
  readonly oddHeader?: HeaderFooterSection;
  readonly oddFooter?: HeaderFooterSection;
  readonly evenHeader?: HeaderFooterSection;
  readonly evenFooter?: HeaderFooterSection;
  readonly firstHeader?: HeaderFooterSection;
  readonly firstFooter?: HeaderFooterSection;
}

export type PageOrder = 'downThenOver' | 'overThenDown';
export type PrintCommentsMode = 'none' | 'atEnd' | 'asDisplayed';
export type PrintCellErrorsMode = 'displayed' | 'blank' | 'dash' | 'na';
export type PageMeasurementUnit = 'in' | 'cm' | 'mm';
export type RulerUnitsPreference = 'default' | PageMeasurementUnit;

export interface PageSheetOptions {
  readonly printGridlines?: boolean;
  readonly printHeadings?: boolean;
  readonly centerHorizontally?: boolean;
  readonly centerVertically?: boolean;
  readonly pageOrder?: PageOrder;
  readonly blackAndWhite?: boolean;
  readonly draftQuality?: boolean;
  readonly printComments?: PrintCommentsMode;
  readonly cellErrorsAs?: PrintCellErrorsMode;
}

export interface SheetPageSetup {
  readonly orientation?: PageOrientation;
  readonly viewMode?: SheetViewMode;
  readonly zoomScale?: number;
  readonly showRowColHeaders?: boolean;
  readonly showFormulas?: boolean;
  readonly showGridlines?: boolean;
  readonly gridlineColor?: string;
  readonly paperSize?: PaperSizeCode;
  readonly margins?: PageMargins;
  readonly scaleMode?: PageScaleMode;
  readonly printQualityDpi?: number;
  readonly firstPageNumber?: number;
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
  readonly printQualityDpi: number;
  readonly firstPageNumber?: number;
  readonly printArea?: CellExtent;
  readonly printTitles?: PrintTitles;
  readonly rowBreaks: readonly number[];
  readonly colBreaks: readonly number[];
  readonly headerFooter?: PageHeaderFooter;
  readonly sheetOptions: Required<PageSheetOptions>;
}

export const INCHES_TO_CM = 2.54;
export const INCHES_TO_MM = 25.4;
export const printQualityOptions: readonly number[] = Object.freeze([150, 300, 600, 1200]);

const imperialRegions = new Set(['US', 'LR', 'MM']);
const imperialTimeZonePrefixes = [
  'America/New_York', 'America/Chicago', 'America/Denver', 'America/Los_Angeles',
  'America/Phoenix', 'America/Anchorage', 'America/Honolulu', 'America/Detroit',
  'America/Indiana/', 'America/Kentucky/', 'America/Boise', 'America/Juneau',
  'America/Sitka', 'America/Yakutat', 'America/Nome', 'America/Adak',
  'America/Menominee', 'America/North_Dakota/', 'Pacific/Honolulu',
  'Africa/Monrovia', 'Asia/Yangon', 'Asia/Rangoon',
];

function isImperialTimeZone(tz: string): boolean {
  return imperialTimeZonePrefixes.some(prefix => tz === prefix || (prefix.endsWith('/') && tz.startsWith(prefix)));
}

export interface MeasurementLocaleHints {
  readonly timeZone?: string | undefined;
  readonly languages?: readonly string[] | undefined;
}

/**
 * Resolves the measurement unit (`'in'` or `'cm'`) from a BCP-47 locale tag and optional
 * browser timezone / language hints (so metric machines with English browser UI get `'cm'`).
 */
export function measurementUnitForLocale(locale?: string, hints?: MeasurementLocaleHints): PageMeasurementUnit {
  const checkTag = (tag: string): PageMeasurementUnit | undefined => {
    const trimmed = tag.trim();
    if (!trimmed) return undefined;
    const regionMatch = /[-_]([A-Za-z]{2})(?:[-_]|$)/.exec(trimmed);
    if (regionMatch) {
      return imperialRegions.has(regionMatch[1]!.toUpperCase()) ? 'in' : 'cm';
    }
    const lang = trimmed.split(/[-_]/)[0]?.toLowerCase() ?? '';
    if (!lang) return undefined;
    return lang === 'en' ? 'in' : 'cm';
  };

  const primary = locale ? checkTag(locale) : undefined;
  if (primary === 'cm') return 'cm';

  // If browser UI is en-US / en / unset, check timezone & secondary languages for metric regions.
  if (hints?.timeZone) {
    return isImperialTimeZone(hints.timeZone) ? 'in' : 'cm';
  }
  if (hints?.languages) {
    for (const lang of hints.languages) {
      if (checkTag(lang) === 'cm') return 'cm';
    }
  }
  return primary ?? 'in';
}

export function inchesToUnit(inches: number, unit: PageMeasurementUnit): number {
  const factor = unit === 'mm' ? INCHES_TO_MM : unit === 'cm' ? INCHES_TO_CM : 1;
  const val = inches * factor;
  return unit === 'mm' ? Math.round(val * 10) / 10 : Math.round(val * 100) / 100;
}

export function unitToInches(value: number, unit: PageMeasurementUnit): number {
  if (unit === 'mm') return value / INCHES_TO_MM;
  return unit === 'cm' ? value / INCHES_TO_CM : value;
}

export function formatMeasure(inches: number, unit: PageMeasurementUnit, locale?: string): string {
  const val = inchesToUnit(inches, unit);
  const formatted = new Intl.NumberFormat(locale || undefined, {
    minimumFractionDigits: 0,
    maximumFractionDigits: unit === 'mm' ? 1 : 2,
  }).format(val);
  return unit === 'mm' ? `${formatted} mm` : unit === 'cm' ? `${formatted} cm` : `${formatted}"`;
}

export function formatPaperDimensions(spec: PaperSizeSpec, unit: PageMeasurementUnit, locale?: string): string {
  if (unit === 'in') return spec.dimensionsLabel;
  const digits = unit === 'mm' ? 1 : 2;
  const w = new Intl.NumberFormat(locale || undefined, { minimumFractionDigits: 0, maximumFractionDigits: digits })
    .format(inchesToUnit(spec.widthInches, unit));
  const h = new Intl.NumberFormat(locale || undefined, { minimumFractionDigits: 0, maximumFractionDigits: digits })
    .format(inchesToUnit(spec.heightInches, unit));
  return `${w} ${unit} × ${h} ${unit}`;
}

export function formatMarginPresetDetail(margins: PageMargins, unit: PageMeasurementUnit, locale?: string): string {
  const t = formatMeasure(margins.top, unit, locale);
  const b = formatMeasure(margins.bottom, unit, locale);
  const l = formatMeasure(margins.left, unit, locale);
  const r = formatMeasure(margins.right, unit, locale);
  return `Top: ${t} Bottom: ${b} Left: ${l} Right: ${r}`;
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
  defaultPrintRowHeightPx: 20,
  defaultPrintColumnWidthPx: 64,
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
  draftQuality: false,
  printComments: 'none',
  cellErrorsAs: 'displayed',
});

export const defaultPageSetup: ResolvedSheetPageSetup = Object.freeze({
  orientation: 'portrait',
  paperSize: 'letter',
  margins: defaultPageMargins,
  scaleMode: Object.freeze({ kind: 'percent' as const, percent: 100 }),
  printQualityDpi: 600,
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
  readonly userName?: string;
  readonly date?: Date;
}

export function expandHeaderFooterText(raw: string, ctx: HeaderFooterContext): string {
  if (!raw) return '';
  const now = ctx.date ?? new Date();
  const dateText = now.toLocaleDateString();
  const timeText = now.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  const author = ctx.userName?.trim() || 'User';
  return raw
    .replaceAll('&[Page]', String(ctx.page))
    .replaceAll('&[Pages]', String(ctx.pages))
    .replaceAll('&[Date]', dateText)
    .replaceAll('&[Time]', timeText)
    .replaceAll('&[Tab]', ctx.tabName)
    .replaceAll('&[Author]', author)
    .replaceAll('&[Path]', '')
    .replaceAll('&[File]', ctx.fileName ?? '');
}

export interface HeaderFooterPreset {
  readonly label: string;
  readonly section: HeaderFooterSection | undefined;
}

/**
 * Builds Excel's built-in Header/Footer preset list without path-based entries
 * (browsers cannot expose local folder paths). The final two entries use the
 * File → Account user name when configured.
 */
export function buildHeaderFooterPresets(options: {
  readonly sheetName: string;
  readonly fileName?: string | undefined;
  readonly userName?: string | undefined;
  readonly date?: Date | undefined;
}): readonly HeaderFooterPreset[] {
  const sheet = options.sheetName || 'Sheet1';
  const file = options.fileName?.trim() || 'Workbook';
  const author = options.userName?.trim() || 'User';
  const dateText = (options.date ?? new Date()).toLocaleDateString();
  return [
    { label: '(none)', section: undefined },
    { label: 'Page 1', section: { center: 'Page &[Page]' } },
    { label: 'Page 1 of ?', section: { center: 'Page &[Page] of &[Pages]' } },
    { label: sheet, section: { center: '&[Tab]' } },
    {
      label: `Confidential; ${dateText}; Page 1`,
      section: { left: 'Confidential', center: '&[Date]', right: 'Page &[Page]' },
    },
    { label: file, section: { center: '&[File]' } },
    { label: `${sheet}; Page 1`, section: { center: '&[Tab]', right: 'Page &[Page]' } },
    {
      label: `${sheet}; Confidential; Page 1`,
      section: { left: '&[Tab]', center: 'Confidential', right: 'Page &[Page]' },
    },
    { label: `${file}; Page 1`, section: { center: '&[File]', right: 'Page &[Page]' } },
    { label: `Page 1; ${sheet}`, section: { center: 'Page &[Page]', right: '&[Tab]' } },
    { label: `Page 1; ${file}`, section: { center: 'Page &[Page]', right: '&[File]' } },
    {
      label: `${author}; Page 1; ${dateText}`,
      section: { left: '&[Author]', center: 'Page &[Page]', right: '&[Date]' },
    },
    {
      label: `Prepared by ${author} ${dateText}; Page 1`,
      section: { left: 'Prepared by &[Author] &[Date]', right: 'Page &[Page]' },
    },
  ];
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
    printQualityDpi: setup?.printQualityDpi ?? defaultPageSetup.printQualityDpi,
    ...(setup?.firstPageNumber !== undefined ? { firstPageNumber: setup.firstPageNumber } : {}),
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
      draftQuality: setup?.sheetOptions?.draftQuality ?? false,
      printComments: setup?.sheetOptions?.printComments ?? 'none',
      cellErrorsAs: setup?.sheetOptions?.cellErrorsAs ?? 'displayed',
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
  const scaleWithDoc = hf.scaleWithDoc === false ? false : undefined;
  const alignWithMargins = hf.alignWithMargins === false ? false : undefined;
  if (
    !differentOddEven && !differentFirst && scaleWithDoc === undefined && alignWithMargins === undefined &&
    !oddHeader && !oddFooter && !evenHeader && !evenFooter && !firstHeader && !firstFooter
  ) {
    return undefined;
  }
  return {
    ...(differentOddEven ? { differentOddEven } : {}),
    ...(differentFirst ? { differentFirst } : {}),
    ...(scaleWithDoc === false ? { scaleWithDoc } : {}),
    ...(alignWithMargins === false ? { alignWithMargins } : {}),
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
  const viewMode = setup.viewMode === 'pageBreakPreview' || setup.viewMode === 'pageLayout' ? setup.viewMode : undefined;
  const zoomScale =
    setup.zoomScale !== undefined && Number.isFinite(setup.zoomScale) && Math.round(setup.zoomScale) !== 100
      ? Math.max(10, Math.min(400, Math.round(setup.zoomScale)))
      : undefined;
  const showRowColHeaders = setup.showRowColHeaders === false ? false : undefined;
  const showFormulas = setup.showFormulas === true ? true : undefined;
  const showGridlines = setup.showGridlines === false ? false : undefined;
  const gridlineColor = typeof setup.gridlineColor === 'string' && /^[0-9A-Fa-f]{6}$/u.test(setup.gridlineColor)
    ? setup.gridlineColor.toUpperCase()
    : undefined;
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
  const printQualityDpi = setup.printQualityDpi !== undefined && setup.printQualityDpi !== 600
    ? setup.printQualityDpi
    : undefined;
  const firstPageNumber = setup.firstPageNumber !== undefined
    ? setup.firstPageNumber
    : undefined;
  const headerFooter = normalizeHeaderFooter(setup.headerFooter);
  const opts = setup.sheetOptions;
  const sheetOptions: PageSheetOptions | undefined = opts && (
    opts.printGridlines || opts.printHeadings || opts.centerHorizontally ||
    opts.centerVertically || (opts.pageOrder && opts.pageOrder !== 'downThenOver') ||
    opts.blackAndWhite || opts.draftQuality ||
    (opts.printComments && opts.printComments !== 'none') ||
    (opts.cellErrorsAs && opts.cellErrorsAs !== 'displayed')
  )
    ? {
        ...(opts.printGridlines ? { printGridlines: true } : {}),
        ...(opts.printHeadings ? { printHeadings: true } : {}),
        ...(opts.centerHorizontally ? { centerHorizontally: true } : {}),
        ...(opts.centerVertically ? { centerVertically: true } : {}),
        ...(opts.pageOrder && opts.pageOrder !== 'downThenOver' ? { pageOrder: opts.pageOrder } : {}),
        ...(opts.blackAndWhite ? { blackAndWhite: true } : {}),
        ...(opts.draftQuality ? { draftQuality: true } : {}),
        ...(opts.printComments && opts.printComments !== 'none' ? { printComments: opts.printComments } : {}),
        ...(opts.cellErrorsAs && opts.cellErrorsAs !== 'displayed' ? { cellErrorsAs: opts.cellErrorsAs } : {}),
      }
    : undefined;

  if (
    !orientation && !viewMode && zoomScale === undefined &&
    showRowColHeaders === undefined && showFormulas === undefined && showGridlines === undefined && !gridlineColor &&
    !paperSize && !margins && !scaleMode &&
    printQualityDpi === undefined && firstPageNumber === undefined &&
    !printArea && !printTitles && !rowBreaks && !colBreaks && !headerFooter && !sheetOptions
  ) {
    return undefined;
  }

  return {
    ...(orientation ? { orientation } : {}),
    ...(viewMode ? { viewMode } : {}),
    ...(zoomScale !== undefined ? { zoomScale } : {}),
    ...(showRowColHeaders !== undefined ? { showRowColHeaders } : {}),
    ...(showFormulas !== undefined ? { showFormulas } : {}),
    ...(showGridlines !== undefined ? { showGridlines } : {}),
    ...(gridlineColor ? { gridlineColor } : {}),
    ...(paperSize ? { paperSize } : {}),
    ...(margins ? { margins } : {}),
    ...(scaleMode ? { scaleMode } : {}),
    ...(printQualityDpi !== undefined ? { printQualityDpi } : {}),
    ...(firstPageNumber !== undefined ? { firstPageNumber } : {}),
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
  readonly isEmpty?: boolean;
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
  readonly workbook?: WorkbookDocument | undefined;
  readonly ignorePrintArea?: boolean | undefined;
}

function paperDimensionsPx(setup: ResolvedSheetPageSetup, ppi: number): { width: number; height: number } {
  const spec = getPaperSizeSpec(setup.paperSize);
  const wIn = setup.orientation === 'landscape' ? spec.heightInches : spec.widthInches;
  const hIn = setup.orientation === 'landscape' ? spec.widthInches : spec.heightInches;
  return { width: wIn * ppi, height: hIn * ppi };
}

function axisIndexAtOffset(
  offsetPx: number,
  sizeAt: (index: number) => number,
  maxIndex: number,
): number {
  let cursor = 0;
  const target = Math.max(0, offsetPx);
  for (let i = 1; i <= maxIndex; i++) {
    const sz = sizeAt(i);
    cursor += sz;
    if (cursor > target) return i;
  }
  return maxIndex;
}

function axisOffsetBefore(index: number, sizeAt: (index: number) => number): number {
  let total = 0;
  for (let i = 1; i < index; i++) total += sizeAt(i);
  return total;
}

function estimateCellTextWidthPx(text: string, fontSizePt: number, bold: boolean): number {
  let units = 0;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (ch === 'i' || ch === 'l' || ch === '1' || ch === '|' || ch === '!' || ch === '.' || ch === ',' || ch === ';' || ch === ':' || ch === "'" || ch === '`') {
      units += 0.34;
    } else if (ch === 'W' || ch === 'M' || ch === '@' || ch === '#' || ch === '%' || ch === '&') {
      units += 0.88;
    } else {
      units += 0.56;
    }
  }
  return units * fontSizePt * (bold ? 1.06 : 1) + 8;
}

function hasVisibleBlankStyle(style: CellStyle | undefined): boolean {
  if (!style) return false;
  if (style.fillRgb !== undefined || style.fillDetails !== undefined) return true;
  if (style.borders !== undefined && style.borders.trim().length > 0) return true;
  if (style.borderDetails) {
    const d = style.borderDetails;
    if (d.top || d.right || d.bottom || d.left || d.diagonalDown || d.diagonalUp) return true;
  }
  return false;
}

function sheetUsedExtent(
  sheet: SheetDocument,
  workbook: WorkbookDocument | undefined,
  rowSizeAt: (index: number) => number,
  colSizeAt: (index: number) => number,
): CellExtent | undefined {
  let minRow = Infinity;
  let minCol = Infinity;
  let maxRow = 0;
  let maxCol = 0;

  const include = (r1: number, c1: number, r2: number, c2: number) => {
    if (r1 < minRow) minRow = r1;
    if (c1 < minCol) minCol = c1;
    if (r2 > maxRow) maxRow = r2;
    if (c2 > maxCol) maxCol = c2;
  };

  const rowBlockerCols = new Map<number, number[]>();
  const rowMerges = new Map<number, CellExtent[]>();
  for (const merge of sheet.merges) {
    include(merge.row, merge.column, merge.row + merge.rows - 1, merge.column + merge.columns - 1);
    for (let r = merge.row; r < merge.row + merge.rows; r++) {
      let list = rowMerges.get(r);
      if (!list) {
        list = [];
        rowMerges.set(r, list);
      }
      list.push(merge);
    }
  }

  for (const cell of sheet.cells) {
    if (rowSizeAt(cell.row) <= 0 || colSizeAt(cell.column) <= 0) continue;
    const hasContent = cell.content.kind !== 'blank';
    const isSpillOrCached = cell.spillOwner !== undefined || cell.cache !== undefined;
    if (!hasContent && !isSpillOrCached && !hasVisibleBlankStyle(cell.style)) continue;
    include(cell.row, cell.column, cell.row, cell.column);
    if (hasContent || cell.spillOwner) {
      let list = rowBlockerCols.get(cell.row);
      if (!list) {
        list = [];
        rowBlockerCols.set(cell.row, list);
      }
      list.push(cell.column);
    }
  }

  for (const group of sheet.sparklineGroups ?? []) {
    for (const sp of group.sparklines) {
      if (rowSizeAt(sp.location.row) <= 0 || colSizeAt(sp.location.column) <= 0) continue;
      include(sp.location.row, sp.location.column, sp.location.row, sp.location.column);
    }
  }

  // Include horizontal overflow of unmerged, non-wrapped left/center text cells up to the nearest blocker
  for (const cell of sheet.cells) {
    if (rowSizeAt(cell.row) <= 0 || colSizeAt(cell.column) <= 0) continue;
    const text = cell.content.kind === 'text'
      ? cell.content.value
      : cell.cache?.kind === 'text'
        ? cell.cache.value
        : '';
    if (!text) continue;
    const style = cell.style;
    if (style?.wrap || style?.shrinkToFit || style?.textRotation) continue;
    const align = style?.alignment;
    if (
      align === 'right' ||
      align === 'fill' ||
      align === 'justify' ||
      align === 'distributed' ||
      align === 'centerContinuous'
    ) {
      continue;
    }
    const mergesOnRow = rowMerges.get(cell.row);
    const isMerged = mergesOnRow?.some(m =>
      cell.column >= m.column && cell.column < m.column + m.columns,
    ) ?? false;
    if (isMerged) continue;

    const fontSizePt = style?.fontSize ?? 11;
    const estWidthPx = estimateCellTextWidthPx(text, fontSizePt, Boolean(style?.bold));
    const colW = colSizeAt(cell.column);
    if (estWidthPx <= colW) continue;

    let endCol = axisIndexAtOffset(
      axisOffsetBefore(cell.column, colSizeAt) + estWidthPx - 1,
      colSizeAt,
      16_384,
    );
    const blockers = rowBlockerCols.get(cell.row);
    let rightBlockerCol: number | undefined;
    if (blockers) {
      for (const bCol of blockers) {
        if (bCol > cell.column && (rightBlockerCol === undefined || bCol < rightBlockerCol)) {
          rightBlockerCol = bCol;
        }
      }
    }
    if (mergesOnRow) {
      for (const m of mergesOnRow) {
        if (m.column > cell.column && (rightBlockerCol === undefined || m.column < rightBlockerCol)) {
          rightBlockerCol = m.column;
        }
      }
    }
    if (rightBlockerCol !== undefined) {
      endCol = Math.min(endCol, rightBlockerCol - 1);
    }
    if (endCol > cell.column) {
      include(cell.row, cell.column, cell.row, endCol);
    }
  }

  if (workbook) {
    const visualPadPx = 6;
    for (const drawing of workbook.drawings ?? []) {
      if (drawing.placement.sheetId !== sheet.id || drawing.hidden) continue;
      const p = drawing.placement;
      const endX = axisOffsetBefore(p.column, colSizeAt) + p.offsetX + p.width + visualPadPx;
      const endY = axisOffsetBefore(p.row, rowSizeAt) + p.offsetY + p.height + visualPadPx;
      const endCol = axisIndexAtOffset(Math.max(0, endX - 1), colSizeAt, 16_384);
      const endRow = axisIndexAtOffset(Math.max(0, endY - 1), rowSizeAt, 1_048_576);
      include(p.row, p.column, Math.max(p.row, endRow), Math.max(p.column, endCol));
    }

    for (const chart of workbook.charts ?? []) {
      if (chart.placement.sheetId !== sheet.id) continue;
      const p = chart.placement;
      const endX = axisOffsetBefore(p.column, colSizeAt) + p.offsetX + p.width + visualPadPx;
      const endY = axisOffsetBefore(p.row, rowSizeAt) + p.offsetY + p.height + visualPadPx;
      const endCol = axisIndexAtOffset(Math.max(0, endX - 1), colSizeAt, 16_384);
      const endRow = axisIndexAtOffset(Math.max(0, endY - 1), rowSizeAt, 1_048_576);
      include(p.row, p.column, Math.max(p.row, endRow), Math.max(p.column, endCol));
    }
  }

  for (const stroke of sheet.inkStrokes ?? []) {
    if (stroke.hidden || stroke.points.length === 0) continue;
    let sMinX = Infinity;
    let sMinY = Infinity;
    let sMaxX = 0;
    let sMaxY = 0;
    for (const pt of stroke.points) {
      if (pt.x < sMinX) sMinX = pt.x;
      if (pt.y < sMinY) sMinY = pt.y;
      if (pt.x > sMaxX) sMaxX = pt.x;
      if (pt.y > sMaxY) sMaxY = pt.y;
    }
    const strokePad = Math.max(6, stroke.width / 2);
    const r1 = axisIndexAtOffset(sMinY, rowSizeAt, 1_048_576);
    const c1 = axisIndexAtOffset(sMinX, colSizeAt, 16_384);
    const r2 = axisIndexAtOffset(sMaxY + strokePad, rowSizeAt, 1_048_576);
    const c2 = axisIndexAtOffset(sMaxX + strokePad, colSizeAt, 16_384);
    include(r1, c1, Math.max(r1, r2), Math.max(c1, c2));
  }

  if (maxRow === 0 || maxCol === 0) return undefined;
  return {
    row: 1,
    column: 1,
    rows: maxRow,
    columns: maxCol,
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

/** Excel prints 96-DPI screen columns ~2% wider than nominal screen px due to printer font/padding metrics. */
const excelPrintColumnOverhead = 1.02;
/** Printed row height matches nominal 96-DPI screen px (1.0×) for Excel A4/Letter parity. */
const excelPrintRowOverhead = 1;

/** Computes default repeatRows / repeatColumns from the first PivotTable with `setPrintTitles` enabled on the sheet. */
function resolvePivotPrintTitles(
  sheet: SheetDocument,
  workbook: WorkbookDocument | undefined,
): { readonly titles: PrintTitles; readonly extentEndRow: number; readonly extentEndCol: number } | undefined {
  const pivot = workbook?.pivots?.find(p => p.target.sheetId === sheet.id && p.setPrintTitles === true && p.extent);
  if (!pivot || !pivot.extent) return undefined;

  let filterRows = 0;
  if (pivot.filters.length > 0) {
    const wrapRaw = Math.max(0, Math.floor(pivot.filterFieldsPerColumn ?? 0));
    const overThenDown = pivot.filterLayout === 'overThenDown';
    const wrap = wrapRaw > 0 ? wrapRaw : pivot.filters.length;
    let maxFilterRow = 0;
    for (let i = 0; i < pivot.filters.length; i++) {
      const fRow = overThenDown ? Math.floor(i / wrap) : (i % wrap);
      if (fRow > maxFilterRow) maxFilterRow = fRow;
    }
    filterRows = maxFilterRow + 2;
  }

  const hasColumnHierarchy = pivot.columns.length > 0;
  const hasMultipleValues = pivot.values.length > 1;
  const valuesInRows = pivot.valuesInRows === true;
  const showFieldHeaders = pivot.showFieldHeaders !== false;
  const hideValuesRow = pivot.hideValuesRow === true;
  const showStandaloneValuesRow = !hasColumnHierarchy && !valuesInRows && hasMultipleValues && showFieldHeaders && !hideValuesRow;
  const headerRows = hasColumnHierarchy
    ? (showFieldHeaders ? 1 : 0) + Math.max(1, pivot.columns.length) + (!valuesInRows && hasMultipleValues ? 1 : 0)
    : (showStandaloneValuesRow ? 2 : 1);

  const extentEndRow = pivot.extent.row + pivot.extent.rows - 1;
  const extentEndCol = pivot.extent.column + pivot.extent.columns - 1;
  const headerStartRow = pivot.target.row + filterRows;
  const headerEndRow = Math.min(extentEndRow, headerStartRow + headerRows - 1);
  const labelCols = pivot.rows.length === 0 && !(valuesInRows && hasMultipleValues)
    ? 0
    : (pivot.reportLayout === 'compact' ? 1 : pivot.rows.length + (valuesInRows && hasMultipleValues ? 1 : 0));

  return {
    titles: {
      repeatRows: { start: headerStartRow, end: headerEndRow },
      ...(labelCols > 0 ? { repeatColumns: { start: pivot.target.column, end: pivot.target.column + labelCols - 1 } } : {}),
    },
    extentEndRow,
    extentEndCol,
  };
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

  const defaultRowH = sheet.defaultRowHeight ?? pageSetupLimits.defaultPrintRowHeightPx;
  const defaultColW = sheet.defaultColumnWidth ?? pageSetupLimits.defaultPrintColumnWidthPx;
  const rowSizeAt = buildSizeLookup(sheet.rows, defaultRowH);
  const colSizeAt = buildSizeLookup(sheet.columns, defaultColW);

  const resolvedArea = options?.rangeOverride
    ?? (!options?.ignorePrintArea ? setup.printArea : undefined)
    ?? sheetUsedExtent(sheet, options?.workbook, rowSizeAt, colSizeAt);
  const isEmpty = resolvedArea === undefined;
  const printableArea: CellExtent = resolvedArea ?? { row: 1, column: 1, rows: 1, columns: 1 };

  const headingWidthPx = setup.sheetOptions.printHeadings ? 44 : 0;
  const headingHeightPx = setup.sheetOptions.printHeadings ? 24 : 0;

  let scale = 1;
  if (setup.scaleMode.kind === 'percent') {
    scale = Math.max(pageSetupLimits.minScale, Math.min(pageSetupLimits.maxScale, setup.scaleMode.percent)) / 100;
  } else {
    const totalW = sumRange(printableArea.column, printableArea.column + printableArea.columns - 1, colSizeAt) * excelPrintColumnOverhead + headingWidthPx;
    const totalH = sumRange(printableArea.row, printableArea.row + printableArea.rows - 1, rowSizeAt) * excelPrintRowOverhead + headingHeightPx;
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

  const pageContentW = Math.max(1, (contentWidthPx / scale - headingWidthPx) / excelPrintColumnOverhead);
  const pageContentH = Math.max(1, (contentHeightPx / scale - headingHeightPx) / excelPrintRowOverhead);

  const pivotPrint = (!setup.printTitles?.repeatRows || !setup.printTitles?.repeatColumns)
    ? resolvePivotPrintTitles(sheet, options?.workbook)
    : undefined;
  const explicitRepeatRows = setup.printTitles?.repeatRows;
  const explicitRepeatCols = setup.printTitles?.repeatColumns;
  const repeatRows = explicitRepeatRows ?? pivotPrint?.titles.repeatRows;
  const repeatColumns = explicitRepeatCols ?? pivotPrint?.titles.repeatColumns;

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

  const shouldRepeatRows = (bandStart: number): boolean => {
    if (!repeatRows || bandStart <= repeatRows.end) return false;
    if (explicitRepeatRows) return true;
    return pivotPrint !== undefined && bandStart <= pivotPrint.extentEndRow;
  };
  const shouldRepeatCols = (bandStart: number): boolean => {
    if (!repeatColumns || bandStart <= repeatColumns.end) return false;
    if (explicitRepeatCols) return true;
    return pivotPrint !== undefined && bandStart <= pivotPrint.extentEndCol;
  };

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
          ...(repeatRows && shouldRepeatRows(rowBand.start) ? { repeatRows } : {}),
          ...(repeatColumns && shouldRepeatCols(colBand.start) ? { repeatColumns } : {}),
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
          ...(repeatRows && shouldRepeatRows(rowBand.start) ? { repeatRows } : {}),
          ...(repeatColumns && shouldRepeatCols(colBand.start) ? { repeatColumns } : {}),
        });
      }
    }
  }

  return {
    printableArea,
    ...(isEmpty ? { isEmpty: true } : {}),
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
