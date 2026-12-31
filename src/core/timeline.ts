import type { DocumentId, WorkbookDocument } from './workbook';

export type BuiltInTimelineStyleId =
  | 'TimeSlicerStyleLight1'
  | 'TimeSlicerStyleLight2'
  | 'TimeSlicerStyleLight3'
  | 'TimeSlicerStyleLight4'
  | 'TimeSlicerStyleLight5'
  | 'TimeSlicerStyleLight6'
  | 'TimeSlicerStyleDark1'
  | 'TimeSlicerStyleDark2'
  | 'TimeSlicerStyleDark3'
  | 'TimeSlicerStyleDark4'
  | 'TimeSlicerStyleDark5'
  | 'TimeSlicerStyleDark6';

export type CustomTimelineStyleId = `CustomTimelineStyle${string}`;
export type TimelineStyleId = BuiltInTimelineStyleId | CustomTimelineStyleId;

export const timelineStyleElementKeys = [
  'wholeTimeline',
  'header',
  'selectionLabel',
  'timeLevel',
  'periodLabels1',
  'periodLabels2',
  'selectedTimeBlock',
  'unselectedTimeBlock',
  'selectedTimeBlockSpace',
] as const;

export type TimelineStyleElementKey = (typeof timelineStyleElementKeys)[number];

export const timelineStyleElementLabels: Readonly<Record<TimelineStyleElementKey, string>> = {
  wholeTimeline: 'Whole Timeline',
  header: 'Header',
  selectionLabel: 'Selection Label',
  timeLevel: 'Time Level',
  periodLabels1: 'Period Labels 1',
  periodLabels2: 'Period Labels 2',
  selectedTimeBlock: 'Selected Time Block',
  unselectedTimeBlock: 'Unselected Time Block',
  selectedTimeBlockSpace: 'Selected Time Block Space',
};

export interface TimelineElementFormat {
  readonly fillRgb?: string;
  readonly textRgb?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strikethrough?: boolean;
  readonly fontFamily?: string;
  readonly fontSize?: number;
  readonly borderRgb?: string;
}

export interface CustomTimelineStyle {
  readonly id: CustomTimelineStyleId;
  readonly name: string;
  readonly elements: Readonly<Partial<Record<TimelineStyleElementKey, TimelineElementFormat>>>;
}

export interface TimelineStyleSpec {
  readonly id: BuiltInTimelineStyleId | CustomTimelineStyleId;
  readonly category: 'Light' | 'Dark' | 'Custom';
  readonly label: string;
  readonly cardBg: string;
  readonly cardBorder: string;
  readonly headerBg: string;
  readonly headerText: string;
  readonly selectionLabelText: string;
  readonly timeLevelText: string;
  readonly periodLabel1Text: string;
  readonly periodLabel2Text: string;
  readonly selectedBlockBg: string;
  readonly selectedBlockBorder: string;
  readonly unselectedBlockBg: string;
  readonly selectedSpaceBg: string;
  readonly unselectedSpaceBg: string;
  readonly scrollbarThumbBg: string;
  readonly headerBold?: boolean;
  readonly headerItalic?: boolean;
  readonly fontFamily?: string;
  readonly fontSize?: number;
}

export const timelineStyles: readonly (TimelineStyleSpec & {
  readonly id: BuiltInTimelineStyleId;
  readonly category: 'Light' | 'Dark';
})[] = [
  {
    id: 'TimeSlicerStyleLight1', category: 'Light', label: 'Light Blue',
    cardBg: '#1e2127', cardBorder: '#5b9bd5', headerBg: 'transparent', headerText: '#e6edf7',
    selectionLabelText: '#8fb4e8', timeLevelText: '#d0d7e2', periodLabel1Text: '#9bb6e0', periodLabel2Text: '#cfd6e2',
    selectedBlockBg: '#4f7fc7', selectedBlockBorder: '#8bb6f0', unselectedBlockBg: '#3a404c',
    selectedSpaceBg: 'rgba(79, 127, 199, 0.25)', unselectedSpaceBg: 'rgba(255, 255, 255, 0.04)', scrollbarThumbBg: '#5c6678',
  },
  {
    id: 'TimeSlicerStyleLight2', category: 'Light', label: 'Light Orange',
    cardBg: '#221f1c', cardBorder: '#ed7d31', headerBg: 'transparent', headerText: '#f7ece4',
    selectionLabelText: '#f4a46e', timeLevelText: '#e0d6cf', periodLabel1Text: '#f0b083', periodLabel2Text: '#dcd3cc',
    selectedBlockBg: '#d97236', selectedBlockBorder: '#f4b183', unselectedBlockBg: '#453c36',
    selectedSpaceBg: 'rgba(217, 114, 54, 0.25)', unselectedSpaceBg: 'rgba(255, 255, 255, 0.04)', scrollbarThumbBg: '#736459',
  },
  {
    id: 'TimeSlicerStyleLight3', category: 'Light', label: 'Light Gray',
    cardBg: '#202020', cardBorder: '#a5a5a5', headerBg: 'transparent', headerText: '#f0f0f0',
    selectionLabelText: '#c4c4c4', timeLevelText: '#d4d4d4', periodLabel1Text: '#b8b8b8', periodLabel2Text: '#d0d0d0',
    selectedBlockBg: '#7a7a7a', selectedBlockBorder: '#c0c0c0', unselectedBlockBg: '#3d3d3d',
    selectedSpaceBg: 'rgba(140, 140, 140, 0.25)', unselectedSpaceBg: 'rgba(255, 255, 255, 0.04)', scrollbarThumbBg: '#666666',
  },
  {
    id: 'TimeSlicerStyleLight4', category: 'Light', label: 'Light Gold',
    cardBg: '#222019', cardBorder: '#ffc000', headerBg: 'transparent', headerText: '#faf3dc',
    selectionLabelText: '#ffd24d', timeLevelText: '#e2dcd0', periodLabel1Text: '#f2ca52', periodLabel2Text: '#ded8c8',
    selectedBlockBg: '#c99700', selectedBlockBorder: '#ffe066', unselectedBlockBg: '#474130',
    selectedSpaceBg: 'rgba(201, 151, 0, 0.25)', unselectedSpaceBg: 'rgba(255, 255, 255, 0.04)', scrollbarThumbBg: '#736a4e',
  },
  {
    id: 'TimeSlicerStyleLight5', category: 'Light', label: 'Light Teal',
    cardBg: '#1b2226', cardBorder: '#4491c4', headerBg: 'transparent', headerText: '#e4f0f7',
    selectionLabelText: '#7cc0eb', timeLevelText: '#ccd8df', periodLabel1Text: '#8ac2e5', periodLabel2Text: '#cbd6dc',
    selectedBlockBg: '#3782b8', selectedBlockBorder: '#7cc0eb', unselectedBlockBg: '#35434c',
    selectedSpaceBg: 'rgba(55, 130, 184, 0.25)', unselectedSpaceBg: 'rgba(255, 255, 255, 0.04)', scrollbarThumbBg: '#536875',
  },
  {
    id: 'TimeSlicerStyleLight6', category: 'Light', label: 'Light Green',
    cardBg: '#1d221b', cardBorder: '#70ad47', headerBg: 'transparent', headerText: '#e9f2e4',
    selectionLabelText: '#9cd177', timeLevelText: '#d0d9cc', periodLabel1Text: '#a0cc81', periodLabel2Text: '#ced6ca',
    selectedBlockBg: '#5d9638', selectedBlockBorder: '#a9d18e', unselectedBlockBg: '#3a4535',
    selectedSpaceBg: 'rgba(93, 150, 56, 0.25)', unselectedSpaceBg: 'rgba(255, 255, 255, 0.04)', scrollbarThumbBg: '#5a6b52',
  },
  {
    id: 'TimeSlicerStyleDark1', category: 'Dark', label: 'Dark Blue',
    cardBg: '#141a24', cardBorder: '#4472c4', headerBg: '#1b2c4c', headerText: '#eaf1fc',
    selectionLabelText: '#8faadc', timeLevelText: '#d5dfef', periodLabel1Text: '#8faadc', periodLabel2Text: '#c8d4e8',
    selectedBlockBg: '#2f5597', selectedBlockBorder: '#6f96db', unselectedBlockBg: '#26334a',
    selectedSpaceBg: 'rgba(47, 85, 151, 0.3)', unselectedSpaceBg: 'rgba(68, 114, 196, 0.08)', scrollbarThumbBg: '#465e8a',
  },
  {
    id: 'TimeSlicerStyleDark2', category: 'Dark', label: 'Dark Orange',
    cardBg: '#211813', cardBorder: '#c55a11', headerBg: '#47220a', headerText: '#fceee5',
    selectionLabelText: '#f4b183', timeLevelText: '#ebd8cc', periodLabel1Text: '#ed9e68', periodLabel2Text: '#e0cfc4',
    selectedBlockBg: '#9e480d', selectedBlockBorder: '#ed7d31', unselectedBlockBg: '#402c20',
    selectedSpaceBg: 'rgba(158, 72, 13, 0.3)', unselectedSpaceBg: 'rgba(197, 90, 17, 0.08)', scrollbarThumbBg: '#785038',
  },
  {
    id: 'TimeSlicerStyleDark3', category: 'Dark', label: 'Dark Gray',
    cardBg: '#171717', cardBorder: '#808080', headerBg: '#2c2c2c', headerText: '#f2f2f2',
    selectionLabelText: '#bfbfbf', timeLevelText: '#d9d9d9', periodLabel1Text: '#b0b0b0', periodLabel2Text: '#cccccc',
    selectedBlockBg: '#525252', selectedBlockBorder: '#9e9e9e', unselectedBlockBg: '#303030',
    selectedSpaceBg: 'rgba(100, 100, 100, 0.3)', unselectedSpaceBg: 'rgba(255, 255, 255, 0.06)', scrollbarThumbBg: '#5e5e5e',
  },
  {
    id: 'TimeSlicerStyleDark4', category: 'Dark', label: 'Dark Gold',
    cardBg: '#211c10', cardBorder: '#bf9000', headerBg: '#473604', headerText: '#faf2dc',
    selectionLabelText: '#ffd966', timeLevelText: '#e8dec5', periodLabel1Text: '#ebcb5c', periodLabel2Text: '#dcd3bd',
    selectedBlockBg: '#8f6c00', selectedBlockBorder: '#ffc000', unselectedBlockBg: '#40361d',
    selectedSpaceBg: 'rgba(143, 108, 0, 0.3)', unselectedSpaceBg: 'rgba(191, 144, 0, 0.08)', scrollbarThumbBg: '#786636',
  },
  {
    id: 'TimeSlicerStyleDark5', category: 'Dark', label: 'Dark Teal',
    cardBg: '#121b24', cardBorder: '#2e75b6', headerBg: '#163552', headerText: '#e6f1fa',
    selectionLabelText: '#9dc3e6', timeLevelText: '#d2e0ed', periodLabel1Text: '#7fb3e0', periodLabel2Text: '#c5d6e6',
    selectedBlockBg: '#1f5a8f', selectedBlockBorder: '#5b9bd5', unselectedBlockBg: '#233647',
    selectedSpaceBg: 'rgba(31, 90, 143, 0.3)', unselectedSpaceBg: 'rgba(46, 117, 182, 0.08)', scrollbarThumbBg: '#3f6282',
  },
  {
    id: 'TimeSlicerStyleDark6', category: 'Dark', label: 'Dark Green',
    cardBg: '#161e13', cardBorder: '#548235', headerBg: '#233816', headerText: '#eaf3e4',
    selectionLabelText: '#a9d18e', timeLevelText: '#d4dfd0', periodLabel1Text: '#95c476', periodLabel2Text: '#c8d4c3',
    selectedBlockBg: '#3e6625', selectedBlockBorder: '#70ad47', unselectedBlockBg: '#2d3b26',
    selectedSpaceBg: 'rgba(62, 102, 37, 0.3)', unselectedSpaceBg: 'rgba(84, 130, 53, 0.08)', scrollbarThumbBg: '#4e6942',
  },
];

const builtInTimelineStyleIds = new Set<string>(timelineStyles.map(s => s.id));
const customTimelineStylePattern = /^CustomTimelineStyle[A-Za-z0-9_-]+$/u;

export function isCustomTimelineStyle(value: string): value is CustomTimelineStyleId {
  return customTimelineStylePattern.test(value);
}

export function isValidTimelineStyle(value: string, customStyles?: readonly CustomTimelineStyle[]): value is TimelineStyleId {
  if (builtInTimelineStyleIds.has(value)) return true;
  if (!isCustomTimelineStyle(value)) return false;
  if (!customStyles) return true;
  return customStyles.some(cs => cs.id === value);
}

function rgbCss(rgb: string | undefined): string | undefined {
  return rgb ? `#${rgb}` : undefined;
}

export function resolveTimelineStyle(
  styleId: TimelineStyleId,
  customStyles?: readonly CustomTimelineStyle[],
): TimelineStyleSpec {
  const builtIn = timelineStyles.find(s => s.id === styleId);
  if (builtIn) return builtIn;
  const custom = customStyles?.find(cs => cs.id === styleId);
  if (!custom) return timelineStyles[0]!;
  const base = timelineStyles[0]!;
  const whole = custom.elements.wholeTimeline;
  const header = custom.elements.header;
  const selLabel = custom.elements.selectionLabel;
  const timeLevel = custom.elements.timeLevel;
  const pl1 = custom.elements.periodLabels1;
  const pl2 = custom.elements.periodLabels2;
  const selBlock = custom.elements.selectedTimeBlock;
  const unselBlock = custom.elements.unselectedTimeBlock;
  const selSpace = custom.elements.selectedTimeBlockSpace;

  const fontFamily = header?.fontFamily ?? whole?.fontFamily;
  const fontSize = header?.fontSize ?? whole?.fontSize;

  return {
    id: custom.id,
    category: 'Custom',
    label: custom.name,
    cardBg: rgbCss(whole?.fillRgb) ?? base.cardBg,
    cardBorder: rgbCss(whole?.borderRgb) ?? base.cardBorder,
    headerBg: rgbCss(header?.fillRgb) ?? base.headerBg,
    headerText: rgbCss(header?.textRgb) ?? rgbCss(whole?.textRgb) ?? base.headerText,
    selectionLabelText: rgbCss(selLabel?.textRgb) ?? rgbCss(whole?.textRgb) ?? base.selectionLabelText,
    timeLevelText: rgbCss(timeLevel?.textRgb) ?? rgbCss(whole?.textRgb) ?? base.timeLevelText,
    periodLabel1Text: rgbCss(pl1?.textRgb) ?? rgbCss(whole?.textRgb) ?? base.periodLabel1Text,
    periodLabel2Text: rgbCss(pl2?.textRgb) ?? rgbCss(whole?.textRgb) ?? base.periodLabel2Text,
    selectedBlockBg: rgbCss(selBlock?.fillRgb) ?? base.selectedBlockBg,
    selectedBlockBorder: rgbCss(selBlock?.borderRgb) ?? rgbCss(whole?.borderRgb) ?? base.selectedBlockBorder,
    unselectedBlockBg: rgbCss(unselBlock?.fillRgb) ?? base.unselectedBlockBg,
    selectedSpaceBg: rgbCss(selSpace?.fillRgb) ?? base.selectedSpaceBg,
    unselectedSpaceBg: base.unselectedSpaceBg,
    scrollbarThumbBg: base.scrollbarThumbBg,
    ...(header?.bold !== undefined ? { headerBold: header.bold } : {}),
    ...(header?.italic !== undefined ? { headerItalic: header.italic } : {}),
    ...(fontFamily !== undefined ? { fontFamily } : {}),
    ...(fontSize !== undefined ? { fontSize } : {}),
  };
}

export type TimelineLevel = 'years' | 'quarters' | 'months' | 'days';

export const timelineLevels: readonly TimelineLevel[] = ['years', 'quarters', 'months', 'days'];

export const timelineLevelLabels: Readonly<Record<TimelineLevel, string>> = {
  years: 'YEARS',
  quarters: 'QUARTERS',
  months: 'MONTHS',
  days: 'DAYS',
};

export interface TimelineAnchor {
  readonly row: number;
  readonly column: number;
  readonly offsetX?: number;
  readonly offsetY?: number;
  readonly width: number;
  readonly height: number;
}

export interface TimelineDocument {
  readonly id: DocumentId;
  readonly name: string;
  readonly caption: string;
  readonly sheetId: DocumentId;
  readonly fieldName: string;
  readonly pivotIds: readonly DocumentId[];
  readonly anchor: TimelineAnchor;
  readonly level: TimelineLevel;
  readonly startDate?: string;
  readonly endDate?: string;
  readonly style: TimelineStyleId;
  readonly showHeader?: boolean;
  readonly showSelectionLabel?: boolean;
  readonly showTimeLevel?: boolean;
  readonly showScrollbar?: boolean;
  readonly zIndex?: number;
  readonly groupId?: DocumentId;
  readonly altText?: string;
}

export function nextTimelineName(document: WorkbookDocument, baseName: string): string {
  const sanitized = baseName.replace(/[^A-Za-z0-9_]/gu, '_') || 'Timeline';
  const used = new Set((document.timelines ?? []).map(t => t.name.toUpperCase()));
  if (!used.has(sanitized.toUpperCase())) return sanitized;
  for (let i = 1; ; i++) {
    const candidate = `${sanitized}_${i}`;
    if (!used.has(candidate.toUpperCase())) return candidate;
  }
}

export interface ParsedIsoDate {
  readonly year: number;
  readonly month: number; // 1..12
  readonly day: number;   // 1..31
}

const isoDatePattern = /^(\d{4})-(\d{2})-(\d{2})$/u;
const shortMonths = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'] as const;
const monthNameMap = new Map<string, number>([
  ['jan', 1], ['january', 1],
  ['feb', 2], ['february', 2],
  ['mar', 3], ['march', 3],
  ['apr', 4], ['april', 4],
  ['may', 5],
  ['jun', 6], ['june', 6],
  ['jul', 7], ['july', 7],
  ['aug', 8], ['august', 8],
  ['sep', 9], ['sept', 9], ['september', 9],
  ['oct', 10], ['october', 10],
  ['nov', 11], ['november', 11],
  ['dec', 12], ['december', 12],
]);

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

function pad4(n: number): string {
  return String(n).padStart(4, '0');
}

export function isValidCalendarDate(year: number, month: number, day: number): boolean {
  if (!Number.isInteger(year) || !Number.isInteger(month) || !Number.isInteger(day)) return false;
  if (year < 1900 || year > 9999 || month < 1 || month > 12 || day < 1 || day > 31) return false;
  if (year === 1900 && month === 2 && day === 29) return true; // Excel serial 60
  const d = new Date(Date.UTC(year, month - 1, day));
  return d.getUTCFullYear() === year && d.getUTCMonth() === month - 1 && d.getUTCDate() === day;
}

export function toIsoDate(year: number, month: number, day: number): string {
  return `${pad4(year)}-${pad2(month)}-${pad2(day)}`;
}

export function parseIsoDate(iso: string): ParsedIsoDate | undefined {
  const m = isoDatePattern.exec(iso);
  if (!m) return undefined;
  const year = Number(m[1]);
  const month = Number(m[2]);
  const day = Number(m[3]);
  if (!isValidCalendarDate(year, month, day)) return undefined;
  return { year, month, day };
}

export function daysInMonth(year: number, month: number): number {
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

export function addDaysToIsoDate(iso: string, deltaDays: number): string {
  const p = parseIsoDate(iso);
  if (!p) return iso;
  if (p.year === 1900 && p.month === 2 && p.day === 29) {
    const base = new Date(Date.UTC(1900, 1, 28));
    base.setUTCDate(base.getUTCDate() + (deltaDays >= 0 ? deltaDays : deltaDays + 1));
    return toIsoDate(base.getUTCFullYear(), base.getUTCMonth() + 1, base.getUTCDate());
  }
  const d = new Date(Date.UTC(p.year, p.month - 1, p.day + deltaDays));
  return toIsoDate(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
}

/**
 * Converts an Excel 1900-epoch serial number to ISO `YYYY-MM-DD`, preserving serial 60 (`1900-02-29`).
 */
export function excelSerialToIsoDate(serial: number): string | undefined {
  if (!Number.isFinite(serial)) return undefined;
  const whole = Math.floor(serial);
  if (whole < 1 || whole > 2958465) return undefined;
  if (whole === 60) return '1900-02-29';
  const adjusted = whole > 60 ? whole - 1 : whole;
  const utcMs = Date.UTC(1899, 11, 31) + adjusted * 86_400_000;
  const d = new Date(utcMs);
  return toIsoDate(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
}

/**
 * Converts an ISO `YYYY-MM-DD` date string to an Excel 1900-epoch serial number.
 */
export function isoDateToExcelSerial(iso: string): number | undefined {
  const p = parseIsoDate(iso);
  if (!p) return undefined;
  if (p.year === 1900 && p.month === 2 && p.day === 29) return 60;
  const utcMs = Date.UTC(p.year, p.month - 1, p.day);
  const baseMs = Date.UTC(1899, 11, 31);
  const diff = Math.round((utcMs - baseMs) / 86_400_000);
  return diff >= 60 ? diff + 1 : diff;
}

/**
 * Returns true if an Excel number format string represents a date (ignoring quoted literals,
 * bracketed locale/color tokens, and pure elapsed-time/duration codes).
 */
export function isDateNumberFormat(code?: string): boolean {
  if (!code) return false;
  const firstSection = code.split(';')[0] ?? code;
  const stripped = firstSection
    .replace(/"[^"]*"/gu, '')
    .replace(/\\./gu, '')
    .replace(/\[[^\]]*\]/gu, '')
    .toLowerCase();
  if (!stripped || stripped === 'general' || stripped === '@') return false;
  if (/[0#?]/u.test(stripped)) return false;
  return /y|d|m{3,}|(?:^|[^h:s])m(?:[^:s]|$)/u.test(stripped);
}

/**
 * Parses a PivotTable cell scalar into an ISO `YYYY-MM-DD` date string.
 * Accepts date-formatted Excel serial numbers (1..2958465) and parseable date strings.
 */
export function parsePivotDateValue(value: unknown, numberFormat?: string): string | undefined {
  if (value === null || value === undefined || typeof value === 'boolean') return undefined;
  if (typeof value === 'number') {
    if (!isDateNumberFormat(numberFormat)) return undefined;
    return excelSerialToIsoDate(value);
  }
  if (typeof value !== 'string') return undefined;
  const trimmed = value.trim();
  if (!trimmed) return undefined;

  // ISO: YYYY-MM-DD or YYYY-MM-DDTHH:mm... or YYYY/MM/DD
  let m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$/u.exec(trimmed);
  if (m) {
    const y = Number(m[1]);
    const mo = Number(m[2]);
    const d = Number(m[3]);
    return isValidCalendarDate(y, mo, d) ? toIsoDate(y, mo, d) : undefined;
  }

  // DD.MM.YYYY (European dot format)
  m = /^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:\s.*)?$/u.exec(trimmed);
  if (m) {
    const d = Number(m[1]);
    const mo = Number(m[2]);
    const y = Number(m[3]);
    return isValidCalendarDate(y, mo, d) ? toIsoDate(y, mo, d) : undefined;
  }

  // MM/DD/YYYY or DD/MM/YYYY (disambiguate when one side > 12; default MDY)
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s.*)?$/u.exec(trimmed);
  if (m) {
    const a = Number(m[1]);
    const b = Number(m[2]);
    const y = Number(m[3]);
    const [mo, d] = a > 12 && b <= 12 ? [b, a] : [a, b];
    return isValidCalendarDate(y, mo, d) ? toIsoDate(y, mo, d) : undefined;
  }

  // "Jan 5, 2025" or "January 5 2025"
  m = /^([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{4})$/u.exec(trimmed);
  if (m) {
    const mo = monthNameMap.get(m[1]!.toLowerCase());
    const d = Number(m[2]);
    const y = Number(m[3]);
    if (mo && isValidCalendarDate(y, mo, d)) return toIsoDate(y, mo, d);
  }

  // "5 Jan 2025" or "5-Jan-2025"
  m = /^(\d{1,2})[\s-]+([A-Za-z]+)[\s-]+(\d{4})$/u.exec(trimmed);
  if (m) {
    const d = Number(m[1]);
    const mo = monthNameMap.get(m[2]!.toLowerCase());
    const y = Number(m[3]);
    if (mo && isValidCalendarDate(y, mo, d)) return toIsoDate(y, mo, d);
  }

  return undefined;
}

export interface TimelinePeriod {
  readonly key: string;
  readonly startDate: string;
  readonly endDate: string;
  readonly label: string;
  readonly groupLabel: string;
}

export function buildTimelinePeriods(minDate: string, maxDate: string, level: TimelineLevel): readonly TimelinePeriod[] {
  const start = parseIsoDate(minDate);
  const end = parseIsoDate(maxDate);
  if (!start || !end) return [];
  const [lo, hi] = minDate <= maxDate ? [start, end] : [end, start];
  const periods: TimelinePeriod[] = [];
  const maxPeriods = 1500;

  if (level === 'years') {
    for (let y = lo.year; y <= hi.year && periods.length < maxPeriods; y++) {
      periods.push({
        key: `${y}`,
        startDate: toIsoDate(y, 1, 1),
        endDate: toIsoDate(y, 12, 31),
        label: String(y),
        groupLabel: '',
      });
    }
    return periods;
  }

  if (level === 'quarters') {
    let y = lo.year;
    let q = Math.floor((lo.month - 1) / 3) + 1;
    const endQ = Math.floor((hi.month - 1) / 3) + 1;
    while ((y < hi.year || (y === hi.year && q <= endQ)) && periods.length < maxPeriods) {
      const mStart = (q - 1) * 3 + 1;
      const mEnd = mStart + 2;
      periods.push({
        key: `${y}-Q${q}`,
        startDate: toIsoDate(y, mStart, 1),
        endDate: toIsoDate(y, mEnd, daysInMonth(y, mEnd)),
        label: `Q${q}`,
        groupLabel: String(y),
      });
      q++;
      if (q > 4) {
        q = 1;
        y++;
      }
    }
    return periods;
  }

  if (level === 'months') {
    let y = lo.year;
    let m = lo.month;
    while ((y < hi.year || (y === hi.year && m <= hi.month)) && periods.length < maxPeriods) {
      periods.push({
        key: `${y}-${pad2(m)}`,
        startDate: toIsoDate(y, m, 1),
        endDate: toIsoDate(y, m, daysInMonth(y, m)),
        label: shortMonths[m - 1]!,
        groupLabel: String(y),
      });
      m++;
      if (m > 12) {
        m = 1;
        y++;
      }
    }
    return periods;
  }

  // days
  let cur = toIsoDate(lo.year, lo.month, lo.day);
  const hiIso = toIsoDate(hi.year, hi.month, hi.day);
  while (cur <= hiIso && periods.length < maxPeriods) {
    const p = parseIsoDate(cur)!;
    periods.push({
      key: cur,
      startDate: cur,
      endDate: cur,
      label: String(p.day),
      groupLabel: `${shortMonths[p.month - 1]} ${p.year}`,
    });
    cur = addDaysToIsoDate(cur, 1);
  }
  return periods;
}

export function dateMatchesTimelineRange(
  dateIso: string,
  startDate?: string,
  endDate?: string,
): boolean {
  if (!startDate && !endDate) return true;
  if (startDate && dateIso < startDate) return false;
  if (endDate && dateIso > endDate) return false;
  return true;
}

function formatSingleDateForLevel(iso: string, level: TimelineLevel): string {
  const p = parseIsoDate(iso);
  if (!p) return iso;
  if (level === 'years') return String(p.year);
  if (level === 'quarters') return `Q${Math.floor((p.month - 1) / 3) + 1} ${p.year}`;
  if (level === 'months') return `${shortMonths[p.month - 1]} ${p.year}`;
  return `${shortMonths[p.month - 1]} ${p.day}, ${p.year}`;
}

export function formatTimelineSelectionLabel(
  startDate: string | undefined,
  endDate: string | undefined,
  level: TimelineLevel,
): string {
  if (!startDate || !endDate) return 'All Time Periods';
  const a = formatSingleDateForLevel(startDate, level);
  const b = formatSingleDateForLevel(endDate, level);
  return a === b ? a : `${a} - ${b}`;
}
