import type { Element } from '@xmldom/xmldom';
import { columnIndex, columnLetters } from '../../core/formula-references';
import {
  formatSheetNameForLocation,
  parseCellReferenceOrRange,
  splitLocationSheetAndRef,
} from '../../core/hyperlink';
import {
  defaultPageMargins,
  normalizePageSetup,
  pageSetupLimits,
  paperSizes,
  resolvePageSetup,
  type AxisSpan,
  type HeaderFooterSection,
  type PageHeaderFooter,
  type PageMargins,
  type PageOrder,
  type PageOrientation,
  type PageScaleMode,
  type PageSheetOptions,
  type PaperSizeCode,
  type PrintCellErrorsMode,
  type PrintCommentsMode,
  type PrintTitles,
  type SheetPageSetup,
  type SheetViewMode,
} from '../../core/page-setup';
import { documentLimits, type CellExtent, type WorkbookDocument } from '../../core/workbook';
import { ordinalNameKey } from '../../core/workbook-validation';
import { exchangeCodes, type XlsxReport } from './xlsx-report';
import { attr, childElements, escapeText, firstChild, isTruthyAttribute, textOf } from './xlsx-xml';

export interface SheetDefinedPrint {
  readonly printArea?: CellExtent;
  readonly printTitles?: PrintTitles;
}

const paperSizeByOoxmlCode = new Map<number, PaperSizeCode>(
  paperSizes.map(spec => [spec.ooxmlCode, spec.code]),
);
const ooxmlCodeByPaperSize = new Map<PaperSizeCode, number>(
  paperSizes.map(spec => [spec.code, spec.ooxmlCode]),
);

const hfTokenToCode: Readonly<Record<string, string>> = {
  '[Page]': '&P',
  '[Pages]': '&N',
  '[Date]': '&D',
  '[Time]': '&T',
  '[Tab]': '&A',
  '[File]': '&F',
  '[Path]': '&Z',
};

const hfCodeToToken: Readonly<Record<string, string>> = {
  P: '&[Page]',
  N: '&[Pages]',
  D: '&[Date]',
  T: '&[Time]',
  A: '&[Tab]',
  F: '&[File]',
  Z: '&[Path]',
};

const hfFormatToggleLetters = new Set(['B', 'I', 'U', 'E', 'S', 'X', 'Y', 'O', 'H']);
const hfImageWarning = 'Header/footer images (legacyDrawingHF) are not supported and were omitted.';

const rowSpanPattern = /^\$?([1-9][0-9]*)(?::\$?([1-9][0-9]*))?$/u;
const colSpanPattern = /^\$?([A-Za-z]{1,3})(?::\$?([A-Za-z]{1,3}))?$/u;

export function parseOoxmlHeaderFooterString(raw: string, report: XlsxReport): HeaderFooterSection | undefined {
  if (!raw) return undefined;
  const buckets: { left: string; center: string; right: string } = { left: '', center: '', right: '' };
  let active: 'left' | 'center' | 'right' = 'center';

  let i = 0;
  while (i < raw.length) {
    const ch = raw[i]!;
    if (ch !== '&') {
      buckets[active] += ch;
      i++;
      continue;
    }
    if (i + 1 >= raw.length) {
      i++;
      continue;
    }
    const next = raw[i + 1]!;
    if (next === '&') {
      buckets[active] += '&';
      i += 2;
      continue;
    }
    if (next === '"') {
      // Inline font/style descriptor: &"Font Name,Bold"
      const close = raw.indexOf('"', i + 2);
      i = close >= 0 ? close + 1 : raw.length;
      continue;
    }
    if (next >= '0' && next <= '9') {
      // Inline font size: &12
      let j = i + 1;
      while (j < raw.length && raw[j]! >= '0' && raw[j]! <= '9') j++;
      i = j;
      continue;
    }
    const upper = next.toUpperCase();
    if (upper === 'L') {
      active = 'left';
      i += 2;
      continue;
    }
    if (upper === 'C') {
      active = 'center';
      i += 2;
      continue;
    }
    if (upper === 'R') {
      active = 'right';
      i += 2;
      continue;
    }
    if (upper === 'K') {
      // Inline color: &KRRGGBB or &K+00500 / &K-00500
      const rest = raw.slice(i + 2);
      if (/^[0-9A-Fa-f]{6}/u.test(rest) || /^[+-]\d{5}/u.test(rest)) {
        i += 8;
      } else {
        i += 2;
      }
      continue;
    }
    if (upper === 'G') {
      report.add(exchangeCodes.pageSetup, hfImageWarning);
      i += 2;
      continue;
    }
    const token = hfCodeToToken[upper];
    if (token !== undefined) {
      buckets[active] += token;
      i += 2;
      continue;
    }
    if (hfFormatToggleLetters.has(upper)) {
      i += 2;
      continue;
    }
    // Skip unknown escape sequence letter
    i += 2;
  }

  let truncated = false;
  const finalize = (value: string): string | undefined => {
    if (!value) return undefined;
    if (value.length > pageSetupLimits.maxHeaderFooterLength) {
      truncated = true;
      return value.slice(0, pageSetupLimits.maxHeaderFooterLength);
    }
    return value;
  };

  const left = finalize(buckets.left);
  const center = finalize(buckets.center);
  const right = finalize(buckets.right);
  if (truncated) {
    report.add(
      exchangeCodes.pageSetup,
      `Header/footer text exceeding ${pageSetupLimits.maxHeaderFooterLength} characters was truncated.`,
    );
  }
  if (left === undefined && center === undefined && right === undefined) return undefined;
  return {
    ...(left !== undefined ? { left } : {}),
    ...(center !== undefined ? { center } : {}),
    ...(right !== undefined ? { right } : {}),
  };
}

function encodeOoxmlHeaderFooterPart(text: string): string {
  return text.replace(/&(\[Page\]|\[Pages\]|\[Date\]|\[Time\]|\[Tab\]|\[File\]|\[Path\]|\[Author\])|&/g, (_match, token?: string) => {
    if (token === '[Author]') {
      return 'User';
    }
    if (token !== undefined) {
      return hfTokenToCode[token] ?? '&&';
    }
    return '&&';
  });
}

export function formatOoxmlHeaderFooterString(section: HeaderFooterSection): string {
  let out = '';
  if (section.left) out += '&L' + encodeOoxmlHeaderFooterPart(section.left);
  if (section.center) out += '&C' + encodeOoxmlHeaderFooterPart(section.center);
  if (section.right) out += '&R' + encodeOoxmlHeaderFooterPart(section.right);
  return out;
}

export function splitUnionParts(formula: string): string[] {
  const parts: string[] = [];
  let start = 0;
  let inQuote = false;
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i]!;
    if (ch === "'") {
      if (inQuote && formula[i + 1] === "'") {
        i++;
      } else {
        inQuote = !inQuote;
      }
      continue;
    }
    if (ch === ',' && !inQuote) {
      const part = formula.slice(start, i).trim();
      if (part) parts.push(part);
      start = i + 1;
    }
  }
  const tail = formula.slice(start).trim();
  if (tail) parts.push(tail);
  return parts;
}

function parseRowSpan(ref: string): AxisSpan | undefined {
  const match = rowSpanPattern.exec(ref.trim());
  if (!match) return undefined;
  const a = Number(match[1]);
  const b = match[2] !== undefined ? Number(match[2]) : a;
  const start = Math.min(a, b);
  const end = Math.max(a, b);
  if (!Number.isInteger(start) || !Number.isInteger(end) || start < 1 || end > documentLimits.rows) {
    return undefined;
  }
  return { start, end };
}

function parseColSpan(ref: string): AxisSpan | undefined {
  const match = colSpanPattern.exec(ref.trim());
  if (!match) return undefined;
  const a = columnIndex(match[1]!);
  const b = match[2] !== undefined ? columnIndex(match[2]) : a;
  const start = Math.min(a, b);
  const end = Math.max(a, b);
  if (!Number.isInteger(start) || !Number.isInteger(end) || start < 1 || end > documentLimits.columns) {
    return undefined;
  }
  return { start, end };
}

export function parsePrintAreaDefinedName(
  formulaBody: string,
  targetSheetName: string,
  report: XlsxReport,
): CellExtent | undefined {
  const parts = splitUnionParts(formulaBody);
  if (parts.length === 0) return undefined;
  if (parts.length > 1) {
    report.add(
      exchangeCodes.pageSetup,
      'Multi-area print areas are not supported; only the first print area was imported.',
    );
  }
  const first = parts[0]!;
  const split = splitLocationSheetAndRef(first);
  if (split?.sheetName !== undefined && ordinalNameKey(split.sheetName) !== ordinalNameKey(targetSheetName)) {
    return undefined;
  }
  const ref = (split ? split.ref : first).trim();
  const extent = parseCellReferenceOrRange(ref);
  if (extent) return extent;
  const colSpan = parseColSpan(ref);
  if (colSpan) {
    return {
      row: 1,
      column: colSpan.start,
      rows: documentLimits.rows,
      columns: colSpan.end - colSpan.start + 1,
    };
  }
  const rowSpan = parseRowSpan(ref);
  if (rowSpan) {
    return {
      row: rowSpan.start,
      column: 1,
      rows: rowSpan.end - rowSpan.start + 1,
      columns: documentLimits.columns,
    };
  }
  report.add(exchangeCodes.pageSetup, 'Unsupported print area reference was omitted.');
  return undefined;
}

export function parsePrintTitlesDefinedName(
  formulaBody: string,
  targetSheetName: string,
  report: XlsxReport,
): PrintTitles | undefined {
  const parts = splitUnionParts(formulaBody);
  if (parts.length === 0) return undefined;
  let repeatRows: AxisSpan | undefined;
  let repeatColumns: AxisSpan | undefined;
  let hadIssue = false;

  for (const part of parts) {
    const split = splitLocationSheetAndRef(part);
    if (split?.sheetName !== undefined && ordinalNameKey(split.sheetName) !== ordinalNameKey(targetSheetName)) {
      hadIssue = true;
      continue;
    }
    const ref = (split ? split.ref : part).trim();
    const rowSpan = parseRowSpan(ref);
    if (rowSpan) {
      if (repeatRows !== undefined) {
        hadIssue = true;
      } else {
        repeatRows = rowSpan;
      }
      continue;
    }
    const colSpan = parseColSpan(ref);
    if (colSpan) {
      if (repeatColumns !== undefined) {
        hadIssue = true;
      } else {
        repeatColumns = colSpan;
      }
      continue;
    }
    hadIssue = true;
  }

  if (hadIssue) {
    report.add(exchangeCodes.pageSetup, 'Unsupported or multi-area print titles were omitted.');
  }
  if (!repeatRows && !repeatColumns) return undefined;
  return {
    ...(repeatRows ? { repeatRows } : {}),
    ...(repeatColumns ? { repeatColumns } : {}),
  };
}

function readBreaks(container: Element | undefined, maxIndex: number, label: string, report: XlsxReport): readonly number[] | undefined {
  if (!container) return undefined;
  const collected = new Set<number>();
  for (const brk of childElements(container, 'brk')) {
    if (!isTruthyAttribute(brk, 'man')) continue;
    const rawId = attr(brk, 'id');
    if (rawId === undefined) continue;
    const id = Number(rawId);
    // OOXML <brk id="K" man="1"/> is a break AFTER row/col K, i.e., BEFORE model index K + 1.
    const modelIndex = id + 1;
    if (!Number.isInteger(id) || id < 1 || modelIndex > maxIndex) continue;
    collected.add(modelIndex);
  }
  if (collected.size === 0) return undefined;
  const sorted = [...collected].sort((a, b) => a - b);
  if (sorted.length > pageSetupLimits.maxManualBreaks) {
    report.add(
      exchangeCodes.pageSetup,
      `${label} exceeded ${pageSetupLimits.maxManualBreaks} manual breaks and were truncated.`,
    );
    return sorted.slice(0, pageSetupLimits.maxManualBreaks);
  }
  return sorted;
}

function readMargin(el: Element, key: keyof PageMargins, report: XlsxReport): number {
  const raw = attr(el, key);
  if (raw === undefined) return defaultPageMargins[key];
  const value = Number(raw);
  if (!Number.isFinite(value)) return defaultPageMargins[key];
  if (value < 0 || value > pageSetupLimits.maxMarginInches) {
    report.add(exchangeCodes.pageSetup, 'Page margins outside supported range were clamped.');
    return Math.min(pageSetupLimits.maxMarginInches, Math.max(0, value));
  }
  return value;
}

function isExplicitlyFalse(el: Element, name: string): boolean {
  const value = attr(el, name);
  return value === '0' || value === 'false';
}

export function readSheetPageSetup(
  raw: Element,
  report: XlsxReport,
  definedPrint?: SheetDefinedPrint,
): SheetPageSetup | undefined {
  if (firstChild(raw, 'legacyDrawingHF')) {
    report.add(exchangeCodes.pageSetup, hfImageWarning);
  }

  const sheetPr = firstChild(raw, 'sheetPr');
  const pageSetUpPr = firstChild(sheetPr, 'pageSetUpPr');
  const fitToPage = pageSetUpPr !== undefined && isTruthyAttribute(pageSetUpPr, 'fitToPage');

  const printOptionsEl = firstChild(raw, 'printOptions');
  const pageMarginsEl = firstChild(raw, 'pageMargins');
  const pageSetupEl = firstChild(raw, 'pageSetup');
  const headerFooterEl = firstChild(raw, 'headerFooter');

  let margins: PageMargins | undefined;
  if (pageMarginsEl) {
    margins = {
      top: readMargin(pageMarginsEl, 'top', report),
      bottom: readMargin(pageMarginsEl, 'bottom', report),
      left: readMargin(pageMarginsEl, 'left', report),
      right: readMargin(pageMarginsEl, 'right', report),
      header: readMargin(pageMarginsEl, 'header', report),
      footer: readMargin(pageMarginsEl, 'footer', report),
    };
  }

  let orientation: PageOrientation | undefined;
  const isChartSheetRoot = raw.localName === 'chartsheet';
  let paperSize: PaperSizeCode | undefined;
  let scaleMode: PageScaleMode | undefined;
  let printQualityDpi: number | undefined;
  let firstPageNumber: number | undefined;
  let pageOrder: PageOrder | undefined;
  let blackAndWhite: boolean | undefined;
  let draftQuality: boolean | undefined;
  let printComments: PrintCommentsMode | undefined;
  let cellErrorsAs: PrintCellErrorsMode | undefined;

  if (pageSetupEl) {
    const rawOrientation = attr(pageSetupEl, 'orientation');
    if (rawOrientation === 'portrait' || rawOrientation === 'landscape') {
      orientation = rawOrientation;
    }

    const rawPaperWidth = attr(pageSetupEl, 'paperWidth');
    const rawPaperHeight = attr(pageSetupEl, 'paperHeight');
    const rawPaperSize = attr(pageSetupEl, 'paperSize');
    if (rawPaperWidth !== undefined || rawPaperHeight !== undefined) {
      paperSize = 'letter';
      report.add(exchangeCodes.pageSetup, 'Custom paper size is not supported and defaulted to Letter.');
    } else if (rawPaperSize !== undefined) {
      const codeNum = Number(rawPaperSize);
      const mapped = Number.isInteger(codeNum) ? paperSizeByOoxmlCode.get(codeNum) : undefined;
      if (mapped !== undefined) {
        paperSize = mapped;
      } else {
        paperSize = 'letter';
        report.add(exchangeCodes.pageSetup, `Unsupported paper size code (${rawPaperSize}) defaulted to Letter.`);
      }
    }

    if (fitToPage) {
      const rawW = attr(pageSetupEl, 'fitToWidth');
      const rawH = attr(pageSetupEl, 'fitToHeight');
      let width = rawW !== undefined ? Number(rawW) : 1;
      let height = rawH !== undefined ? Number(rawH) : 1;
      if (!Number.isFinite(width) || !Number.isInteger(width)) width = 1;
      if (!Number.isFinite(height) || !Number.isInteger(height)) height = 1;
      if (width < 0 || width > pageSetupLimits.maxFitPages) {
        report.add(exchangeCodes.pageSetup, 'Fit-to page counts outside supported range were clamped.');
        width = Math.min(pageSetupLimits.maxFitPages, Math.max(0, width));
      }
      if (height < 0 || height > pageSetupLimits.maxFitPages) {
        report.add(exchangeCodes.pageSetup, 'Fit-to page counts outside supported range were clamped.');
        height = Math.min(pageSetupLimits.maxFitPages, Math.max(0, height));
      }
      if (width !== 0 || height !== 0) {
        scaleMode = { kind: 'fitTo', width, height };
      }
    } else {
      const rawScale = attr(pageSetupEl, 'scale');
      if (rawScale !== undefined) {
        const parsedScale = Number(rawScale);
        if (Number.isFinite(parsedScale) && Number.isInteger(parsedScale)) {
          if (parsedScale < pageSetupLimits.minScale || parsedScale > pageSetupLimits.maxScale) {
            report.add(exchangeCodes.pageSetup, 'Scale percent outside 10-400% was clamped.');
          }
          const percent = Math.min(pageSetupLimits.maxScale, Math.max(pageSetupLimits.minScale, parsedScale));
          scaleMode = { kind: 'percent', percent };
        }
      }
    }

    const rawDpi = attr(pageSetupEl, 'horizontalDpi') ?? attr(pageSetupEl, 'verticalDpi');
    if (rawDpi !== undefined) {
      const dpi = Number(rawDpi);
      if (Number.isInteger(dpi) && dpi >= 72 && dpi <= 2400) {
        printQualityDpi = dpi;
      }
    }

    if (isTruthyAttribute(pageSetupEl, 'useFirstPageNumber')) {
      const rawFirst = attr(pageSetupEl, 'firstPageNumber');
      if (rawFirst !== undefined) {
        const num = Number(rawFirst);
        if (Number.isFinite(num) && Number.isInteger(num)) {
          if (num < 1 || num > 9999) {
            report.add(exchangeCodes.pageSetup, 'First page number outside 1-9999 was clamped.');
          }
          firstPageNumber = Math.min(9999, Math.max(1, num));
        }
      }
    }

    const rawOrder = attr(pageSetupEl, 'pageOrder');
    if (rawOrder === 'overThenDown' || rawOrder === 'downThenOver') {
      pageOrder = rawOrder;
    }
    if (isTruthyAttribute(pageSetupEl, 'blackAndWhite')) blackAndWhite = true;
    if (isTruthyAttribute(pageSetupEl, 'draft')) draftQuality = true;

    const rawComments = attr(pageSetupEl, 'cellComments');
    if (rawComments === 'none' || rawComments === 'asDisplayed' || rawComments === 'atEnd') {
      printComments = rawComments;
    }

    const rawErrors = attr(pageSetupEl, 'errors');
    if (rawErrors === 'displayed' || rawErrors === 'blank' || rawErrors === 'dash') {
      cellErrorsAs = rawErrors;
    } else if (rawErrors === 'NA') {
      cellErrorsAs = 'na';
    }
  } else if (fitToPage) {
    scaleMode = { kind: 'fitTo', width: 1, height: 1 };
  }
  if (isChartSheetRoot && orientation === undefined) {
    orientation = 'landscape';
  }

  let headerFooter: PageHeaderFooter | undefined;
  if (headerFooterEl) {
    const oddHeaderText = textOf(firstChild(headerFooterEl, 'oddHeader'));
    const oddFooterText = textOf(firstChild(headerFooterEl, 'oddFooter'));
    const evenHeaderText = textOf(firstChild(headerFooterEl, 'evenHeader'));
    const evenFooterText = textOf(firstChild(headerFooterEl, 'evenFooter'));
    const firstHeaderText = textOf(firstChild(headerFooterEl, 'firstHeader'));
    const firstFooterText = textOf(firstChild(headerFooterEl, 'firstFooter'));

    const oddHeader = oddHeaderText !== undefined ? parseOoxmlHeaderFooterString(oddHeaderText, report) : undefined;
    const oddFooter = oddFooterText !== undefined ? parseOoxmlHeaderFooterString(oddFooterText, report) : undefined;
    const evenHeader = evenHeaderText !== undefined ? parseOoxmlHeaderFooterString(evenHeaderText, report) : undefined;
    const evenFooter = evenFooterText !== undefined ? parseOoxmlHeaderFooterString(evenFooterText, report) : undefined;
    const firstHeader = firstHeaderText !== undefined ? parseOoxmlHeaderFooterString(firstHeaderText, report) : undefined;
    const firstFooter = firstFooterText !== undefined ? parseOoxmlHeaderFooterString(firstFooterText, report) : undefined;

    const differentOddEven = isTruthyAttribute(headerFooterEl, 'differentOddEven') ? true : undefined;
    const differentFirst = isTruthyAttribute(headerFooterEl, 'differentFirst') ? true : undefined;
    const scaleWithDoc = isExplicitlyFalse(headerFooterEl, 'scaleWithDoc') ? false : undefined;
    const alignWithMargins = isExplicitlyFalse(headerFooterEl, 'alignWithMargins') ? false : undefined;

    headerFooter = {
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

  const rowBreaks = readBreaks(firstChild(raw, 'rowBreaks'), documentLimits.rows, 'Row breaks', report);
  const colBreaks = readBreaks(firstChild(raw, 'colBreaks'), documentLimits.columns, 'Column breaks', report);

  const printGridlines = printOptionsEl !== undefined && isTruthyAttribute(printOptionsEl, 'gridLines');
  const printHeadings = printOptionsEl !== undefined && isTruthyAttribute(printOptionsEl, 'headings');
  const centerHorizontally = printOptionsEl !== undefined && isTruthyAttribute(printOptionsEl, 'horizontalCentered');
  const centerVertically = printOptionsEl !== undefined && isTruthyAttribute(printOptionsEl, 'verticalCentered');

  const sheetOptions: PageSheetOptions = {
    ...(printGridlines ? { printGridlines: true } : {}),
    ...(printHeadings ? { printHeadings: true } : {}),
    ...(centerHorizontally ? { centerHorizontally: true } : {}),
    ...(centerVertically ? { centerVertically: true } : {}),
    ...(pageOrder !== undefined ? { pageOrder } : {}),
    ...(blackAndWhite ? { blackAndWhite: true } : {}),
    ...(draftQuality ? { draftQuality: true } : {}),
    ...(printComments !== undefined ? { printComments } : {}),
    ...(cellErrorsAs !== undefined ? { cellErrorsAs } : {}),
  };

  const sheetViewEl = firstChild(firstChild(raw, 'sheetViews'), 'sheetView');
  const rawViewAttr = attr(sheetViewEl, 'view');
  const viewMode: SheetViewMode | undefined =
    rawViewAttr === 'pageLayout' || rawViewAttr === 'pageBreakPreview'
      ? rawViewAttr
      : undefined;
  const rawZoomAttr = attr(sheetViewEl, 'zoomScale');
  const parsedZoom = rawZoomAttr !== undefined ? Number(rawZoomAttr) : Number.NaN;
  const chartSheetFitsToWindow = isChartSheetRoot && attr(sheetViewEl, 'zoomToFit') !== '0';
  const zoomScale =
    !chartSheetFitsToWindow && Number.isFinite(parsedZoom) && parsedZoom >= 10 && parsedZoom <= 400 && Math.round(parsedZoom) !== 100
      ? Math.round(parsedZoom)
      : undefined;
  const rawShowHeaders = attr(sheetViewEl, 'showRowColHeaders');
  const showRowColHeaders = rawShowHeaders === '0' || rawShowHeaders === 'false' ? false : undefined;
  const rawShowFormulas = attr(sheetViewEl, 'showFormulas');
  const showFormulas = rawShowFormulas === '1' || rawShowFormulas === 'true' ? true : undefined;
  const rawShowGridLines = attr(sheetViewEl, 'showGridLines');
  const showGridlines = rawShowGridLines === '0' || rawShowGridLines === 'false' ? false : undefined;

  const setup: SheetPageSetup = {
    ...(orientation !== undefined ? { orientation } : {}),
    ...(viewMode !== undefined ? { viewMode } : {}),
    ...(zoomScale !== undefined ? { zoomScale } : {}),
    ...(showRowColHeaders !== undefined ? { showRowColHeaders } : {}),
    ...(showFormulas !== undefined ? { showFormulas } : {}),
    ...(showGridlines !== undefined ? { showGridlines } : {}),
    ...(paperSize !== undefined ? { paperSize } : {}),
    ...(margins !== undefined ? { margins } : {}),
    ...(scaleMode !== undefined ? { scaleMode } : {}),
    ...(printQualityDpi !== undefined ? { printQualityDpi } : {}),
    ...(firstPageNumber !== undefined ? { firstPageNumber } : {}),
    ...(definedPrint?.printArea ? { printArea: definedPrint.printArea } : {}),
    ...(definedPrint?.printTitles ? { printTitles: definedPrint.printTitles } : {}),
    ...(rowBreaks !== undefined ? { rowBreaks } : {}),
    ...(colBreaks !== undefined ? { colBreaks } : {}),
    ...(headerFooter !== undefined ? { headerFooter } : {}),
    sheetOptions,
  };

  return normalizePageSetup(setup);
}

export function writeSheetPageSetUpPrXml(pageSetup: SheetPageSetup | undefined): string {
  return pageSetup?.scaleMode?.kind === 'fitTo' ? '<pageSetUpPr fitToPage="1"/>' : '';
}

function writeHeaderFooterXml(hf: PageHeaderFooter | undefined): string {
  if (!hf) return '';
  const attrs: string[] = [];
  if (hf.differentOddEven) attrs.push('differentOddEven="1"');
  if (hf.differentFirst) attrs.push('differentFirst="1"');
  if (hf.scaleWithDoc === false) attrs.push('scaleWithDoc="0"');
  if (hf.alignWithMargins === false) attrs.push('alignWithMargins="0"');

  const children: string[] = [];
  const pushPart = (tag: string, section: HeaderFooterSection | undefined) => {
    if (!section) return;
    const encoded = formatOoxmlHeaderFooterString(section);
    if (encoded) children.push(`<${tag}>${escapeText(encoded)}</${tag}>`);
  };
  pushPart('oddHeader', hf.oddHeader);
  pushPart('oddFooter', hf.oddFooter);
  pushPart('evenHeader', hf.evenHeader);
  pushPart('evenFooter', hf.evenFooter);
  pushPart('firstHeader', hf.firstHeader);
  pushPart('firstFooter', hf.firstFooter);

  if (attrs.length === 0 && children.length === 0) return '';
  const attrStr = attrs.length > 0 ? ' ' + attrs.join(' ') : '';
  return children.length > 0
    ? `<headerFooter${attrStr}>${children.join('')}</headerFooter>`
    : `<headerFooter${attrStr}/>`;
}

function writeBreaksXml(tag: 'rowBreaks' | 'colBreaks', breaks: readonly number[], maxOther: number): string {
  if (breaks.length === 0) return '';
  const items = breaks
    .map(b => `<brk id="${b - 1}" max="${maxOther}" man="1"/>`)
    .join('');
  return `<${tag} count="${breaks.length}" manualBreakCount="${breaks.length}">${items}</${tag}>`;
}

/**
 * Serializes worksheet print/page-setup elements in strict ECMA-376 CT_Worksheet order:
 * printOptions -> pageMargins -> pageSetup -> headerFooter -> rowBreaks -> colBreaks.
 */
export function writeSheetPageSetupXml(pageSetup: SheetPageSetup | undefined): string {
  if (!pageSetup) return '';
  const resolved = resolvePageSetup(pageSetup);
  const opts = resolved.sheetOptions;

  const printOptsAttrs: string[] = [];
  if (opts.centerHorizontally) printOptsAttrs.push('horizontalCentered="1"');
  if (opts.centerVertically) printOptsAttrs.push('verticalCentered="1"');
  if (opts.printHeadings) printOptsAttrs.push('headings="1"');
  if (opts.printGridlines) printOptsAttrs.push('gridLines="1"');
  const printOptionsXml = printOptsAttrs.length > 0 ? `<printOptions ${printOptsAttrs.join(' ')}/>` : '';

  const m = resolved.margins;
  const pageMarginsXml =
    `<pageMargins left="${m.left}" right="${m.right}" top="${m.top}" bottom="${m.bottom}" header="${m.header}" footer="${m.footer}"/>`;

  const psAttrs: string[] = [];
  if (resolved.paperSize !== 'letter') {
    const code = ooxmlCodeByPaperSize.get(resolved.paperSize);
    if (code !== undefined) psAttrs.push(`paperSize="${code}"`);
  }
  if (resolved.scaleMode.kind === 'fitTo') {
    psAttrs.push(`fitToWidth="${resolved.scaleMode.width}"`, `fitToHeight="${resolved.scaleMode.height}"`);
  } else if (resolved.scaleMode.percent !== 100) {
    psAttrs.push(`scale="${resolved.scaleMode.percent}"`);
  }
  if (resolved.firstPageNumber !== undefined) {
    psAttrs.push(`firstPageNumber="${resolved.firstPageNumber}"`, 'useFirstPageNumber="1"');
  }
  if (opts.pageOrder !== 'downThenOver') {
    psAttrs.push(`pageOrder="${opts.pageOrder}"`);
  }
  if (resolved.orientation !== 'portrait') {
    psAttrs.push(`orientation="${resolved.orientation}"`);
  }
  if (opts.blackAndWhite) psAttrs.push('blackAndWhite="1"');
  if (opts.draftQuality) psAttrs.push('draft="1"');
  if (opts.printComments !== 'none') psAttrs.push(`cellComments="${opts.printComments}"`);
  if (opts.cellErrorsAs !== 'displayed') {
    psAttrs.push(`errors="${opts.cellErrorsAs === 'na' ? 'NA' : opts.cellErrorsAs}"`);
  }
  if (resolved.printQualityDpi !== 600) {
    psAttrs.push(`horizontalDpi="${resolved.printQualityDpi}"`, `verticalDpi="${resolved.printQualityDpi}"`);
  }
  const pageSetupXml = psAttrs.length > 0 ? `<pageSetup ${psAttrs.join(' ')}/>` : '';

  const headerFooterXml = writeHeaderFooterXml(resolved.headerFooter);
  const rowBreaksXml = writeBreaksXml('rowBreaks', resolved.rowBreaks, 16383);
  const colBreaksXml = writeBreaksXml('colBreaks', resolved.colBreaks, 1048575);

  return printOptionsXml + pageMarginsXml + pageSetupXml + headerFooterXml + rowBreaksXml + colBreaksXml;
}

export function writeWorkbookPrintDefinedNameEntries(document: WorkbookDocument): readonly string[] {
  const entries: string[] = [];
  document.sheets.forEach((sheet, sheetIndex) => {
    const pageSetup = sheet.pageSetup;
    if (!pageSetup) return;
    const prefix = formatSheetNameForLocation(sheet.name);
    if (pageSetup.printArea) {
      const pa = pageSetup.printArea;
      const startRef = `$${columnLetters(pa.column)}$${pa.row}`;
      const endRow = pa.row + pa.rows - 1;
      const endCol = pa.column + pa.columns - 1;
      const ref = pa.rows === 1 && pa.columns === 1
        ? startRef
        : `${startRef}:$${columnLetters(endCol)}$${endRow}`;
      entries.push(
        `<definedName name="_xlnm.Print_Area" localSheetId="${sheetIndex}">${escapeText(`${prefix}!${ref}`)}</definedName>`,
      );
    }
    if (pageSetup.printTitles) {
      const parts: string[] = [];
      const rc = pageSetup.printTitles.repeatColumns;
      if (rc) parts.push(`${prefix}!$${columnLetters(rc.start)}:$${columnLetters(rc.end)}`);
      const rr = pageSetup.printTitles.repeatRows;
      if (rr) parts.push(`${prefix}!$${rr.start}:$${rr.end}`);
      if (parts.length > 0) {
        entries.push(
          `<definedName name="_xlnm.Print_Titles" localSheetId="${sheetIndex}">${escapeText(parts.join(','))}</definedName>`,
        );
      }
    }
  });
  return entries;
}

export function writeWorkbookPrintDefinedNamesXml(document: WorkbookDocument): string {
  const entries = writeWorkbookPrintDefinedNameEntries(document);
  return entries.length > 0 ? `<definedNames>${entries.join('')}</definedNames>` : '';
}
