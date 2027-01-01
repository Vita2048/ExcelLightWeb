import type { SheetConditionalFormatResult } from '../../calculation/conditional-format';
import { computePivotOverlays } from '../../calculation/pivot-engine';
import type { SheetSparklineResult } from '../../calculation/sparkline';
import {
  computeSheetPagination,
  expandHeaderFooterText,
  pageSetupLimits,
  paperSizes,
  resolvePageSetup,
  type AxisSpan,
  type HeaderFooterSection,
  type PrintPageSpec,
  type ResolvedSheetPageSetup,
  type SheetPageSetup,
  type SheetPagination,
} from '../../core/page-setup';
import { cellBorders } from '../../core/formats/borders';
import { commentDefaults, type CellComment } from '../../core/comment';
import { mergeAt } from '../../application/border-commands';
import { buildConnectorSvgPath, buildShapeSvgPaths } from '../../core/shape-geometry';
import { buildChiselHighlighterPath } from '../../core/ink';
import {
  findCell,
  findColumnStyle,
  findRowStyle,
  isChartSheet,
  type CellDocument,
  type CellExtent,
  type CellStyle,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
  type WorkbookName,
} from '../../core/workbook';
import {
  applyConditionalFormatStyle,
  drawAlignedText,
  drawCellFill,
  effectiveCellStyle,
  usesLightPaper,
  type DefaultCellFont,
  type RichTextDrawOptions,
} from '../../grid/cell-appearance';
import {
  canCellOverflow,
  getSheetRowBlockers,
  getSheetRowMerges,
} from '../../grid/cell-overflow';
import { hasTrue3dEffects, type DrawingTextRun, type DrawingTextStyle, type MediaAsset, type PictureObject, type ShapeObject } from '../../core/drawing';
import { renderDrawing3dToDataUrl } from '../drawings/drawing-3d-renderer';
import { resolveGradientStops, shapeTexturePresets } from '../drawings/shape-fills';
import { textTransformPresets } from '../drawings/text-effects';
import { renderWarpedTextToCanvas } from '../drawings/text-warp-renderer';
import { getShapeSvgFilterSpec, type ShapeSvgFilterSpec } from '../drawings/shape-svg-effects';
import { drawBorder } from '../../grid/border-rendering';
import { drawConditionalIcon, drawDataBar } from '../../grid/conditional-format-rendering';
import { drawSparkline } from '../../grid/sparkline-rendering';
import { columnName } from '../../grid/grid-geometry';
import { presentCell } from '../../grid/grid-selection';

export type PrintScope = 'activeSheet' | 'entireWorkbook' | 'selection';

export interface PrintJobPage {
  readonly sheet: SheetDocument;
  readonly sheetIndex: number;
  readonly pageSpec: PrintPageSpec;
  readonly pagination: SheetPagination;
  readonly globalPageNumber: number;
  readonly totalPages: number;
  readonly resolvedSetup: ResolvedSheetPageSetup;
  readonly commentsPage?: readonly CellComment[] | undefined;
}

export interface BuildPrintJobOptions {
  readonly setupOverride?: SheetPageSetup | undefined;
  readonly selection?: CellExtent | undefined;
  readonly pixelsPerInch?: number | undefined;
  readonly ignorePrintArea?: boolean | undefined;
}

export interface PrintFilterCollateOptions {
  readonly fromPage?: number | undefined;
  readonly toPage?: number | undefined;
  readonly copies?: number | undefined;
  readonly collated?: boolean | undefined;
}

/**
 * Filters a print job by 1-based inclusive page range and repeats pages according to
 * Copies and Collated/Uncollated settings.
 */
export function filterAndCollatePrintPages(
  pages: readonly PrintJobPage[],
  options: PrintFilterCollateOptions,
): readonly PrintJobPage[] {
  if (pages.length === 0) return [];
  const total = pages.length;
  let filtered: readonly PrintJobPage[] = pages;
  if (options.fromPage !== undefined || options.toPage !== undefined) {
    const start = options.fromPage !== undefined
      ? Math.max(1, Math.min(total, Math.floor(options.fromPage)))
      : 1;
    const end = options.toPage !== undefined
      ? Math.max(start, Math.min(total, Math.floor(options.toPage)))
      : total;
    filtered = pages.slice(start - 1, end);
  }
  const copies = Math.max(1, Math.min(99, Math.floor(options.copies ?? 1)));
  if (copies <= 1) return filtered;
  const collated = options.collated ?? true;
  const out: PrintJobPage[] = [];
  if (collated) {
    for (let c = 0; c < copies; c++) {
      for (const p of filtered) out.push(p);
    }
  } else {
    for (const p of filtered) {
      for (let c = 0; c < copies; c++) out.push(p);
    }
  }
  return out;
}

/**
 * Builds the ordered list of printable pages across active sheet, entire workbook, or selection.
 */
function commentCellRef(row: number, column: number): string {
  let n = column;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return `${letters || 'A'}${row}`;
}

function chunkCommentsForPages(
  comments: readonly CellComment[],
  contentBoxW: number,
  contentBoxH: number,
): readonly (readonly CellComment[])[] {
  const sorted = [...comments].sort((a, b) => a.row - b.row || a.column - b.column);
  const usableH = Math.max(80, contentBoxH - 12);
  const lineH = 15;
  const valueW = Math.max(60, contentBoxW - 76);
  const charsPerLine = Math.max(20, Math.floor(valueW / 6.5));
  const pages: CellComment[][] = [];
  let current: CellComment[] = [];
  let usedH = 0;

  for (const comment of sorted) {
    const paragraphs = (comment.text || '').split('\n');
    let textLines = 0;
    for (const p of paragraphs) {
      textLines += Math.max(1, Math.ceil(p.length / charsPerLine));
    }
    const authorLines = comment.author ? 1 : 0;
    const entryH = lineH * (1 + authorLines + textLines) + lineH;
    if (current.length > 0 && usedH + entryH > usableH) {
      pages.push(current);
      current = [];
      usedH = 0;
    }
    current.push(comment);
    usedH += entryH;
  }
  if (current.length > 0) pages.push(current);
  return pages;
}

export function buildPrintJobPages(
  workbook: WorkbookDocument,
  activeSheetId: DocumentId,
  scope: PrintScope,
  options?: BuildPrintJobOptions,
): readonly PrintJobPage[] {
  const sheetsToPrint: { sheet: SheetDocument; sheetIndex: number; rangeOverride?: CellExtent }[] = [];
  if (scope === 'entireWorkbook') {
    workbook.sheets.forEach((sheet, sheetIndex) => {
      if (!sheet.hidden) {
        sheetsToPrint.push({ sheet, sheetIndex });
      }
    });
  } else {
    const sheetIndex = workbook.sheets.findIndex(s => s.id === activeSheetId);
    const sheet = sheetIndex >= 0 ? workbook.sheets[sheetIndex]! : workbook.sheets[0];
    if (sheet) {
      sheetsToPrint.push({
        sheet,
        sheetIndex: Math.max(0, sheetIndex),
        ...(scope === 'selection' && options?.selection ? { rangeOverride: options.selection } : {}),
      });
    }
  }

  const perSheet = sheetsToPrint.map(entry => {
    const mergedSetup = options?.setupOverride
      ? { ...entry.sheet.pageSetup, ...options.setupOverride }
      : entry.sheet.pageSetup;
    if (isChartSheet(entry.sheet)) {
      const ppi = options?.pixelsPerInch ?? pageSetupLimits.pixelsPerInch;
      const resolvedSetup = resolvePageSetup({ orientation: 'landscape', ...mergedSetup });
      const paper = paperSizes.find(p => p.code === resolvedSetup.paperSize) ?? paperSizes[0]!;
      const wIn = resolvedSetup.orientation === 'landscape' ? paper.heightInches : paper.widthInches;
      const hIn = resolvedSetup.orientation === 'landscape' ? paper.widthInches : paper.heightInches;
      const paperWidthPx = Math.max(1, Math.round(wIn * ppi));
      const paperHeightPx = Math.max(1, Math.round(hIn * ppi));
      const contentWidthPx = Math.max(1, paperWidthPx - (resolvedSetup.margins.left + resolvedSetup.margins.right) * ppi);
      const contentHeightPx = Math.max(1, paperHeightPx - (resolvedSetup.margins.top + resolvedSetup.margins.bottom) * ppi);
      const pagination: SheetPagination = {
        printableArea: { row: 1, column: 1, rows: 1, columns: 1 },
        isEmpty: false,
        paperWidthPx,
        paperHeightPx,
        contentWidthPx,
        contentHeightPx,
        scale: 1,
        pages: [{
          pageNumber: 1,
          rowPageIndex: 0,
          colPageIndex: 0,
          extent: { row: 1, column: 1, rows: 1, columns: 1 },
        }],
        rowPageCount: 1,
        colPageCount: 1,
        autoRowBreaks: [],
        autoColBreaks: [],
      };
      return { ...entry, pagination, resolvedSetup };
    }
    const pagination = computeSheetPagination(entry.sheet, {
      ...(mergedSetup ? { setupOverride: mergedSetup } : {}),
      ...(entry.rangeOverride ? { rangeOverride: entry.rangeOverride } : {}),
      ...(options?.pixelsPerInch !== undefined ? { pixelsPerInch: options.pixelsPerInch } : {}),
      workbook,
      ignorePrintArea: options?.ignorePrintArea,
    });
    const resolvedSetup = resolvePageSetup(mergedSetup);
    return { ...entry, pagination, resolvedSetup };
  });

  const ppiForComments = options?.pixelsPerInch ?? pageSetupLimits.pixelsPerInch;
  const sheetCommentPages = perSheet.map(item => {
    if (item.resolvedSetup.sheetOptions.printComments !== 'atEnd' || !item.sheet.comments?.length) {
      return [] as readonly (readonly CellComment[])[];
    }
    const contentW = Math.max(80, item.pagination.paperWidthPx - (item.resolvedSetup.margins.left + item.resolvedSetup.margins.right) * ppiForComments);
    const contentH = Math.max(80, item.pagination.paperHeightPx - (item.resolvedSetup.margins.top + item.resolvedSetup.margins.bottom) * ppiForComments);
    return chunkCommentsForPages(item.sheet.comments, contentW, contentH);
  });

  const totalPages = perSheet.reduce(
    (sum, item, idx) => sum + item.pagination.pages.length + (sheetCommentPages[idx]?.length ?? 0),
    0,
  );
  const result: PrintJobPage[] = [];
  let globalPageNumber = 1;
  perSheet.forEach((item, idx) => {
    for (const pageSpec of item.pagination.pages) {
      result.push({
        sheet: item.sheet,
        sheetIndex: item.sheetIndex,
        pageSpec,
        pagination: item.pagination,
        globalPageNumber: globalPageNumber++,
        totalPages,
        resolvedSetup: item.resolvedSetup,
      });
    }
    const lastSpec = item.pagination.pages[item.pagination.pages.length - 1];
    const commentChunks = sheetCommentPages[idx] ?? [];
    if (lastSpec && commentChunks.length > 0) {
      commentChunks.forEach((commentsChunk, chunkIdx) => {
        result.push({
          sheet: item.sheet,
          sheetIndex: item.sheetIndex,
          pageSpec: { ...lastSpec, pageNumber: item.pagination.pages.length + chunkIdx + 1 },
          pagination: item.pagination,
          globalPageNumber: globalPageNumber++,
          totalPages,
          resolvedSetup: item.resolvedSetup,
          commentsPage: commentsChunk,
        });
      });
    }
  });
  return result;
}

function parseHexRgb(rgb: string): [number, number, number] | undefined {
  const cleaned = rgb.trim().replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/.test(cleaned)) return undefined;
  return [
    Number.parseInt(cleaned.slice(0, 2), 16),
    Number.parseInt(cleaned.slice(2, 4), 16),
    Number.parseInt(cleaned.slice(4, 6), 16),
  ];
}

function relativeLuminance(rgb: string): number | undefined {
  const parsed = parseHexRgb(rgb);
  if (!parsed) return undefined;
  const [r, g, b] = parsed;
  return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255;
}

/**
 * Adapts dark-mode default ink colors to legible white-paper print ink colors.
 */
export function resolvePrintInkColor(
  rgb: string | undefined,
  role: 'text' | 'fill' | 'border',
  blackAndWhite: boolean,
  hasDarkFill = false,
): string | undefined {
  if (blackAndWhite) {
    if (role === 'fill') return undefined;
    return '#000000';
  }
  if (role === 'fill') {
    return rgb ? (rgb.startsWith('#') ? rgb : `#${rgb}`) : undefined;
  }
  if (!rgb) return hasDarkFill && !blackAndWhite ? '#FFFFFF' : '#000000';
  const normalized = rgb.startsWith('#') ? rgb : `#${rgb}`;
  if (role === 'text') {
    const lum = relativeLuminance(normalized);
    if (lum !== undefined && lum > 0.72 && !hasDarkFill) {
      return '#000000';
    }
  }
  return normalized;
}

export interface ResolvedHeaderFooter {
  readonly headerLeft: string;
  readonly headerCenter: string;
  readonly headerRight: string;
  readonly footerLeft: string;
  readonly footerCenter: string;
  readonly footerRight: string;
}

function pickSection(
  setup: ResolvedSheetPageSetup,
  kind: 'header' | 'footer',
  pageNumber: number,
): HeaderFooterSection | undefined {
  const hf = setup.headerFooter;
  if (!hf) return undefined;
  if (hf.differentFirst && pageNumber === 1) {
    return kind === 'header' ? hf.firstHeader : hf.firstFooter;
  }
  if (hf.differentOddEven && pageNumber % 2 === 0) {
    return kind === 'header' ? hf.evenHeader : hf.evenFooter;
  }
  return kind === 'header' ? hf.oddHeader : hf.oddFooter;
}

/**
 * Resolves and expands header/footer sections for a given print page.
 */
export function resolveHeaderFooterForPage(
  setup: ResolvedSheetPageSetup,
  page: Pick<PrintJobPage, 'sheet' | 'globalPageNumber' | 'totalPages'>,
  fileName?: string,
  date?: Date,
  userName?: string,
): ResolvedHeaderFooter {
  const header = pickSection(setup, 'header', page.globalPageNumber);
  const footer = pickSection(setup, 'footer', page.globalPageNumber);
  const firstOffset = (setup.firstPageNumber ?? 1) - 1;
  const ctx = {
    page: page.globalPageNumber + firstOffset,
    pages: page.totalPages,
    tabName: page.sheet.name,
    ...(fileName !== undefined ? { fileName } : {}),
    ...(userName !== undefined ? { userName } : {}),
    ...(date !== undefined ? { date } : {}),
  };
  return {
    headerLeft: header?.left ? expandHeaderFooterText(header.left, ctx) : '',
    headerCenter: header?.center ? expandHeaderFooterText(header.center, ctx) : '',
    headerRight: header?.right ? expandHeaderFooterText(header.right, ctx) : '',
    footerLeft: footer?.left ? expandHeaderFooterText(footer.left, ctx) : '',
    footerCenter: footer?.center ? expandHeaderFooterText(footer.center, ctx) : '',
    footerRight: footer?.right ? expandHeaderFooterText(footer.right, ctx) : '',
  };
}

/**
 * Builds the ordered list of visible row or column indices for a printed page,
 * prepending any repeat span indices without duplicating indices in the main extent.
 */
export function buildPageAxisIndices(
  extentStart: number,
  extentCount: number,
  repeatSpan: AxisSpan | undefined,
  hiddenSet: ReadonlySet<number>,
): readonly number[] {
  const indices: number[] = [];
  const seen = new Set<number>();
  if (repeatSpan) {
    for (let i = repeatSpan.start; i <= repeatSpan.end; i++) {
      if (hiddenSet.has(i) || seen.has(i)) continue;
      seen.add(i);
      indices.push(i);
    }
  }
  const extentEnd = extentStart + extentCount - 1;
  for (let i = extentStart; i <= extentEnd; i++) {
    if (hiddenSet.has(i) || seen.has(i)) continue;
    seen.add(i);
    indices.push(i);
  }
  return indices;
}

export interface PrintRenderContext {
  readonly workbook: WorkbookDocument;
  readonly fileName?: string | undefined;
  readonly userName?: string | undefined;
  readonly separator?: ',' | ';' | undefined;
  readonly date?: Date | undefined;
  readonly showMargins?: boolean | undefined;
  readonly hideInk?: boolean | undefined;
  readonly showAllComments?: boolean | undefined;
  readonly conditionalFormatsBySheet?: ReadonlyMap<DocumentId, SheetConditionalFormatResult> | undefined;
  readonly sparklinesBySheet?: ReadonlyMap<DocumentId, SheetSparklineResult> | undefined;
  readonly mediaImages?: ReadonlyMap<DocumentId, HTMLImageElement> | undefined;
  readonly drawingImages?: ReadonlyMap<DocumentId, { readonly img: HTMLImageElement; readonly pad: number }> | undefined;
  readonly chartImages?: ReadonlyMap<DocumentId, HTMLImageElement> | undefined;
  readonly figureImages?: ReadonlyMap<string, HTMLImageElement> | undefined;
}

function escapeSvgAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function buildShapeFillSvgDefs(
  drawing: ShapeObject,
  mediaAssets?: readonly MediaAsset[],
): { readonly defsXml: string; readonly fillAttr: string } {
  const fill = drawing.fill;
  if (!fill || fill.kind === 'none') {
    return { defsXml: '', fillAttr: 'none' };
  }
  if (fill.kind === 'solid') {
    return {
      defsXml: '',
      fillAttr: fill.colorRgb ? `#${escapeSvgAttr(fill.colorRgb)}` : 'none',
    };
  }
  if (fill.kind === 'gradient') {
    const { preset, startColor, midColor, endColor } = resolveGradientStops(fill.colorRgb, fill.gradientVariant);
    if (preset.kind === 'radial') {
      const cx = preset.cx ?? '50%';
      const cy = preset.cy ?? '50%';
      const r = cx === '50%' && cy === '50%' ? '60%' : '85%';
      return {
        defsXml:
          `<radialGradient id="fill" cx="${escapeSvgAttr(cx)}" cy="${escapeSvgAttr(cy)}" r="${r}">` +
          `<stop offset="0%" stop-color="${escapeSvgAttr(startColor)}"/>` +
          `<stop offset="55%" stop-color="${escapeSvgAttr(midColor)}"/>` +
          `<stop offset="100%" stop-color="${escapeSvgAttr(endColor)}"/>` +
          `</radialGradient>`,
        fillAttr: 'url(#fill)',
      };
    }
    return {
      defsXml:
        `<linearGradient id="fill" x1="${escapeSvgAttr(preset.x1)}" y1="${escapeSvgAttr(preset.y1)}" x2="${escapeSvgAttr(preset.x2)}" y2="${escapeSvgAttr(preset.y2)}">` +
        `<stop offset="0%" stop-color="${escapeSvgAttr(startColor)}"/>` +
        `<stop offset="50%" stop-color="${escapeSvgAttr(midColor)}"/>` +
        `<stop offset="100%" stop-color="${escapeSvgAttr(endColor)}"/>` +
        `</linearGradient>`,
      fillAttr: 'url(#fill)',
    };
  }
  if (fill.kind === 'texture') {
    const tex = shapeTexturePresets.find(t => t.id === fill.textureId) ?? shapeTexturePresets[0]!;
    let motifXml = '';
    if (tex.motif === 'weave') {
      motifXml =
        `<path d="M0 4 H24 M0 12 H24 M0 20 H24" stroke="${escapeSvgAttr(tex.accentHex)}" stroke-width="1.2" opacity="0.5"/>` +
        `<path d="M4 0 V24 M12 0 V24 M20 0 V24" stroke="${escapeSvgAttr(tex.highlightHex)}" stroke-width="1" opacity="0.45"/>`;
    } else if (tex.motif === 'wood') {
      motifXml =
        `<path d="M0 5 Q8 2 16 5 T24 5" fill="none" stroke="${escapeSvgAttr(tex.accentHex)}" stroke-width="2.2" opacity="0.65"/>` +
        `<path d="M0 14 Q10 17 18 13 T24 14" fill="none" stroke="${escapeSvgAttr(tex.highlightHex)}" stroke-width="1.4" opacity="0.55"/>` +
        `<path d="M0 21 Q6 19 14 22 T24 21" fill="none" stroke="${escapeSvgAttr(tex.accentHex)}" stroke-width="1.8" opacity="0.6"/>`;
    } else if (tex.motif === 'drops') {
      motifXml =
        `<circle cx="6" cy="7" r="3.2" fill="${escapeSvgAttr(tex.accentHex)}" opacity="0.5"/>` +
        `<circle cx="5.2" cy="6" r="1" fill="${escapeSvgAttr(tex.highlightHex)}" opacity="0.85"/>` +
        `<circle cx="17" cy="17" r="4" fill="${escapeSvgAttr(tex.accentHex)}" opacity="0.45"/>` +
        `<circle cx="15.8" cy="15.8" r="1.2" fill="${escapeSvgAttr(tex.highlightHex)}" opacity="0.85"/>`;
    } else if (tex.motif === 'stone') {
      motifXml =
        `<path d="M0 10 L10 4 L19 13 L24 8" fill="none" stroke="${escapeSvgAttr(tex.highlightHex)}" stroke-width="1.8" opacity="0.55"/>` +
        `<path d="M2 22 L14 15 L22 23" fill="none" stroke="${escapeSvgAttr(tex.accentHex)}" stroke-width="1.5" opacity="0.6"/>`;
    } else if (tex.motif === 'cork') {
      motifXml =
        `<rect x="2" y="3" width="4" height="3" fill="${escapeSvgAttr(tex.accentHex)}" opacity="0.65"/>` +
        `<rect x="13" y="5" width="5" height="4" fill="${escapeSvgAttr(tex.highlightHex)}" opacity="0.55"/>` +
        `<rect x="7" y="14" width="6" height="4" fill="${escapeSvgAttr(tex.accentHex)}" opacity="0.6"/>` +
        `<rect x="18" y="17" width="4" height="4" fill="${escapeSvgAttr(tex.highlightHex)}" opacity="0.5"/>`;
    } else if (tex.motif === 'paper') {
      motifXml =
        `<path d="M0 8 L9 3 L16 12 L24 6" fill="none" stroke="${escapeSvgAttr(tex.accentHex)}" stroke-width="1.4" opacity="0.45"/>` +
        `<path d="M3 20 L12 14 L21 21" fill="none" stroke="${escapeSvgAttr(tex.highlightHex)}" stroke-width="1.2" opacity="0.55"/>`;
    }
    return {
      defsXml:
        `<pattern id="fill" width="24" height="24" patternUnits="userSpaceOnUse">` +
        `<rect width="24" height="24" fill="${escapeSvgAttr(tex.baseHex)}"/>${motifXml}</pattern>`,
      fillAttr: 'url(#fill)',
    };
  }
  if (fill.kind === 'picture' && fill.mediaId) {
    const asset = mediaAssets?.find(m => m.id === fill.mediaId);
    if (asset) {
      return {
        defsXml:
          `<pattern id="fill" width="100%" height="100%" patternContentUnits="objectBoundingBox">` +
          `<image href="data:${escapeSvgAttr(asset.mimeType)};base64,${asset.dataBase64}" width="1" height="1" preserveAspectRatio="xMidYMid slice"/>` +
          `</pattern>`,
        fillAttr: 'url(#fill)',
      };
    }
  }
  return { defsXml: '', fillAttr: 'none' };
}

function computeSvgPathsBounds(
  paths: readonly { readonly d: string }[],
  w: number,
  h: number,
): { readonly minX: number; readonly minY: number; readonly maxX: number; readonly maxY: number } {
  let minX = 0;
  let minY = 0;
  let maxX = w;
  let maxY = h;
  const expand = (x: number, y: number): void => {
    if (x < minX) minX = x;
    if (y < minY) minY = y;
    if (x > maxX) maxX = x;
    if (y > maxY) maxY = y;
  };
  const tokenRe = /[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/g;

  for (const path of paths) {
    const tokens = path.d.match(tokenRe);
    if (!tokens) continue;
    let i = 0;
    let cmd = '';
    let cx = 0;
    let cy = 0;
    let sx = 0;
    let sy = 0;
    const isCmd = (t: string) => /^[A-Za-z]$/.test(t);
    const nextNum = (): number => Number.parseFloat(tokens[i++]!);

    while (i < tokens.length) {
      if (isCmd(tokens[i]!)) {
        cmd = tokens[i++]!;
      }
      if (!cmd) break;
      const rel = cmd === cmd.toLowerCase();
      const upper = cmd.toUpperCase();
      if (upper === 'Z') {
        cx = sx;
        cy = sy;
        cmd = '';
        continue;
      }
      if (upper === 'M') {
        if (i + 1 >= tokens.length || isCmd(tokens[i]!) || isCmd(tokens[i + 1]!)) break;
        const x = (rel ? cx : 0) + nextNum();
        const y = (rel ? cy : 0) + nextNum();
        cx = x;
        cy = y;
        sx = x;
        sy = y;
        expand(x, y);
        cmd = rel ? 'l' : 'L';
      } else if (upper === 'L' || upper === 'T') {
        if (i + 1 >= tokens.length || isCmd(tokens[i]!) || isCmd(tokens[i + 1]!)) break;
        const x = (rel ? cx : 0) + nextNum();
        const y = (rel ? cy : 0) + nextNum();
        cx = x;
        cy = y;
        expand(x, y);
      } else if (upper === 'H') {
        if (i >= tokens.length || isCmd(tokens[i]!)) break;
        cx = (rel ? cx : 0) + nextNum();
        expand(cx, cy);
      } else if (upper === 'V') {
        if (i >= tokens.length || isCmd(tokens[i]!)) break;
        cy = (rel ? cy : 0) + nextNum();
        expand(cx, cy);
      } else if (upper === 'C') {
        if (i + 5 >= tokens.length) break;
        const x1 = (rel ? cx : 0) + nextNum();
        const y1 = (rel ? cy : 0) + nextNum();
        const x2 = (rel ? cx : 0) + nextNum();
        const y2 = (rel ? cy : 0) + nextNum();
        const x = (rel ? cx : 0) + nextNum();
        const y = (rel ? cy : 0) + nextNum();
        expand(x1, y1);
        expand(x2, y2);
        expand(x, y);
        cx = x;
        cy = y;
      } else if (upper === 'S' || upper === 'Q') {
        if (i + 3 >= tokens.length) break;
        const x1 = (rel ? cx : 0) + nextNum();
        const y1 = (rel ? cy : 0) + nextNum();
        const x = (rel ? cx : 0) + nextNum();
        const y = (rel ? cy : 0) + nextNum();
        expand(x1, y1);
        expand(x, y);
        cx = x;
        cy = y;
      } else if (upper === 'A') {
        if (i + 6 >= tokens.length) break;
        nextNum(); // rx
        nextNum(); // ry
        nextNum(); // xAxisRotation
        nextNum(); // largeArcFlag
        nextNum(); // sweepFlag
        const x = (rel ? cx : 0) + nextNum();
        const y = (rel ? cy : 0) + nextNum();
        expand(x, y);
        cx = x;
        cy = y;
      } else {
        break;
      }
    }
  }
  return { minX, minY, maxX, maxY };
}

function buildSvgFilterDefXml(
  spec: ShapeSvgFilterSpec,
  x: number,
  y: number,
  width: number,
  height: number,
): string {
  const { bevel, innerShadow: inner, outerShadow: outer, glow, softEdgeBlur, sketch } = spec;
  const hasSoftBlur = softEdgeBlur !== undefined && softEdgeBlur > 0;
  const softBlur = hasSoftBlur ? softEdgeBlur : 0;
  const parts: string[] = [
    `<filter id="fx" filterUnits="userSpaceOnUse" x="${x}" y="${y}" width="${width}" height="${height}" color-interpolation-filters="sRGB">`,
  ];
  if (bevel) {
    parts.push(
      `<feGaussianBlur in="SourceAlpha" stdDeviation="${bevel.stdDeviation}" result="bevBlur"/>`,
      `<feSpecularLighting in="bevBlur" surfaceScale="${bevel.surfaceScale}" specularConstant="${bevel.specularConstant}" specularExponent="${bevel.specularExponent}" lighting-color="#ffffff" result="bevSpec"><feDistantLight azimuth="${bevel.azimuth}" elevation="${bevel.elevation}"/></feSpecularLighting>`,
      `<feComposite in="bevSpec" in2="SourceAlpha" operator="in" result="bevHighlight"/>`,
      `<feSpecularLighting in="bevBlur" surfaceScale="${bevel.surfaceScale}" specularConstant="0.62" specularExponent="14" lighting-color="#ffffff" result="bevDarkLight"><feDistantLight azimuth="${(bevel.azimuth + 180) % 360}" elevation="${Math.max(16, bevel.elevation - 8)}"/></feSpecularLighting>`,
      `<feColorMatrix in="bevDarkLight" type="matrix" values="0 0 0 0 0  0 0 0 0 0  0 0 0 0 0  0 0 0 0.34 0" result="bevDarkTinted"/>`,
      `<feComposite in="bevDarkTinted" in2="SourceAlpha" operator="in" result="bevDarkClip"/>`,
      `<feComposite in="SourceGraphic" in2="bevHighlight" operator="arithmetic" k1="0" k2="1" k3="0.42" k4="0" result="bevLit"/>`,
      `<feMerge result="bevPrimary"><feMergeNode in="bevLit"/><feMergeNode in="bevDarkClip"/></feMerge>`,
      bevel.stepRadius
        ? `<feMorphology in="SourceAlpha" operator="erode" radius="${bevel.stepRadius}" result="bevStepAlpha"/>` +
          `<feGaussianBlur in="bevStepAlpha" stdDeviation="1.1" result="bevStepBlur"/>` +
          `<feSpecularLighting in="bevStepBlur" surfaceScale="${bevel.surfaceScale}" specularConstant="0.9" specularExponent="22" lighting-color="#ffffff" result="bevStepSpec"><feDistantLight azimuth="${bevel.azimuth}" elevation="${bevel.elevation}"/></feSpecularLighting>` +
          `<feComposite in="bevStepSpec" in2="bevStepAlpha" operator="in" result="bevStepHi"/>` +
          `<feSpecularLighting in="bevStepBlur" surfaceScale="${bevel.surfaceScale}" specularConstant="0.75" specularExponent="16" lighting-color="#ffffff" result="bevStepDarkRaw"><feDistantLight azimuth="${(bevel.azimuth + 180) % 360}" elevation="${Math.max(16, bevel.elevation - 8)}"/></feSpecularLighting>` +
          `<feColorMatrix in="bevStepDarkRaw" type="matrix" values="0 0 0 0 0  0 0 0 0 0  0 0 0 0 0  0 0 0 0.46 0" result="bevStepDarkTinted"/>` +
          `<feComposite in="bevStepDarkTinted" in2="SourceAlpha" operator="in" result="bevStepDark"/>` +
          `<feComposite in="bevPrimary" in2="bevStepHi" operator="arithmetic" k1="0" k2="1" k3="0.45" k4="0" result="bevStepLit"/>` +
          `<feMerge result="bevBase"><feMergeNode in="bevStepLit"/><feMergeNode in="bevStepDark"/></feMerge>`
        : `<feOffset in="bevPrimary" dx="0" dy="0" result="bevBase"/>`,
    );
  } else {
    parts.push(`<feOffset in="SourceGraphic" dx="0" dy="0" result="bevBase"/>`);
  }
  if (inner) {
    parts.push(
      `<feComponentTransfer in="SourceAlpha" result="inAlpha"><feFuncA type="table" tableValues="1 0"/></feComponentTransfer>`,
      `<feGaussianBlur in="inAlpha" stdDeviation="${inner.stdDeviation}" result="inBlur"/>`,
      `<feOffset in="inBlur" dx="${inner.dx}" dy="${inner.dy}" result="inOffset"/>`,
      `<feFlood flood-color="#000000" flood-opacity="${inner.opacity}" result="inFlood"/>`,
      `<feComposite in="inFlood" in2="inOffset" operator="in" result="inShadow"/>`,
      `<feComposite in="inShadow" in2="SourceAlpha" operator="in" result="inShadowClip"/>`,
      `<feMerge result="withInner"><feMergeNode in="bevBase"/><feMergeNode in="inShadowClip"/></feMerge>`,
    );
  } else {
    parts.push(`<feOffset in="bevBase" dx="0" dy="0" result="withInner"/>`);
  }
  if (glow) {
    parts.push(
      `<feGaussianBlur in="SourceAlpha" stdDeviation="${glow.stdDeviation}" result="glowBlur"/>`,
      `<feFlood flood-color="#${glow.colorRgb}" flood-opacity="0.92" result="glowFlood"/>`,
      `<feComposite in="glowFlood" in2="glowBlur" operator="in" result="glowImg"/>`,
    );
  }
  if (outer) {
    parts.push(
      `<feGaussianBlur in="SourceAlpha" stdDeviation="${outer.stdDeviation}" result="outBlur"/>`,
      `<feOffset in="outBlur" dx="${outer.dx}" dy="${outer.dy}" result="outOffset"/>`,
      `<feComponentTransfer in="outOffset" result="outShadow"><feFuncA type="linear" slope="${outer.opacity}"/></feComponentTransfer>`,
    );
  }
  parts.push(
    `<feMerge result="merged">`,
    outer ? `<feMergeNode in="outShadow"/>` : '',
    glow ? `<feMergeNode in="glowImg"/>` : '',
    `<feMergeNode in="withInner"/>`,
    `</feMerge>`,
  );
  if (hasSoftBlur) {
    parts.push(`<feGaussianBlur in="merged" stdDeviation="${softBlur}" result="afterSoft"/>`);
  }
  if (sketch) {
    parts.push(
      `<feTurbulence type="fractalNoise" baseFrequency="${sketch.baseFrequency}" numOctaves="${sketch.numOctaves}" seed="7" result="sketchNoise"/>`,
      `<feDisplacementMap in="${hasSoftBlur ? 'afterSoft' : 'merged'}" in2="sketchNoise" scale="${sketch.scale}" xChannelSelector="R" yChannelSelector="G"/>`,
    );
  }
  parts.push(`</filter>`);
  return parts.join('');
}

function parseBorderRadiusPx(borderRadius: string | undefined, w: number, h: number): number {
  if (!borderRadius) return 0;
  const trimmed = borderRadius.trim();
  const maxR = Math.min(w, h) / 2;
  if (trimmed.endsWith('%')) {
    const pct = Number.parseFloat(trimmed);
    return Number.isFinite(pct) && pct > 0 ? Math.min(maxR, (pct / 100) * Math.min(w, h)) : 0;
  }
  const px = Number.parseFloat(trimmed);
  return Number.isFinite(px) && px > 0 ? Math.min(maxR, px) : 0;
}

/**
 * Generates a self-contained SVG data URL for a PictureObject with 2D effects
 * (glow, shadow, bevel, soft edges, rounded corners, border, crop, opacity).
 */
export function buildPictureEffectSvgDataUrl(
  drawing: PictureObject,
  mediaAssets?: readonly MediaAsset[],
): { readonly dataUrl: string; readonly pad: number } | undefined {
  const w = Math.max(1, drawing.placement.width);
  const h = Math.max(1, drawing.placement.height);
  const spec = getShapeSvgFilterSpec(drawing.effects, drawing.border?.sketch);
  const radiusPx = parseBorderRadiusPx(drawing.effects?.borderRadius, w, h);
  const hasBorder = Boolean(drawing.border?.colorRgb);
  if (!spec.active && radiusPx <= 0 && !hasBorder) return undefined;

  const asset = mediaAssets?.find(m => m.id === drawing.mediaId);
  if (!asset) return undefined;

  const pad = spec.active ? Math.max(24, Math.ceil((spec.glow?.stdDeviation ?? 0) * 3 + 8)) : 0;
  const defs: string[] = [];
  if (spec.active) {
    defs.push(buildSvgFilterDefXml(spec, -pad, -pad, w + pad * 2, h + pad * 2));
  }
  const crop = drawing.crop;
  const hasCrop = Boolean(crop && (crop.top > 0 || crop.right > 0 || crop.bottom > 0 || crop.left > 0));
  const useClip = radiusPx > 0 || hasCrop;
  if (useClip) {
    defs.push(
      `<clipPath id="picClip"><rect x="0" y="0" width="${w}" height="${h}" rx="${radiusPx}" ry="${radiusPx}"/></clipPath>`,
    );
  }

  let imgX = 0;
  let imgY = 0;
  let imgW = w;
  let imgH = h;
  if (hasCrop && crop) {
    const visW = Math.max(0.05, 1 - crop.left - crop.right);
    const visH = Math.max(0.05, 1 - crop.top - crop.bottom);
    imgW = w / visW;
    imgH = h / visH;
    imgX = -crop.left * imgW;
    imgY = -crop.top * imgH;
  }

  const borderEl = hasBorder && drawing.border?.colorRgb
    ? `<rect x="0" y="0" width="${w}" height="${h}" rx="${radiusPx}" ry="${radiusPx}" fill="none" stroke="#${escapeSvgAttr(drawing.border.colorRgb)}" stroke-width="${drawing.border.width ?? 1.5}"/>`
    : '';
  const groupAttrs = [
    spec.active ? 'filter="url(#fx)"' : '',
    drawing.opacity !== undefined && drawing.opacity < 1 ? `opacity="${Math.max(0, drawing.opacity)}"` : '',
  ].filter(Boolean).join(' ');

  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${w + pad * 2}" height="${h + pad * 2}" viewBox="${-pad} ${-pad} ${w + pad * 2} ${h + pad * 2}">` +
    (defs.length > 0 ? `<defs>${defs.join('')}</defs>` : '') +
    `<g${groupAttrs ? ` ${groupAttrs}` : ''}>` +
    `<image href="data:${escapeSvgAttr(asset.mimeType)};base64,${asset.dataBase64}" x="${imgX}" y="${imgY}" width="${imgW}" height="${imgH}" preserveAspectRatio="none"${useClip ? ' clip-path="url(#picClip)"' : ''}/>` +
    borderEl +
    `</g></svg>`;
  return {
    dataUrl: `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`,
    pad,
  };
}

/**
 * Generates a self-contained SVG data URL with the exact DrawingOverlay filter chain
 * (bevel, inner/outer shadow, glow, soft edges, sketch) and fill defs for high-DPI Canvas 2D printing.
 */
export function buildShapeEffectSvgDataUrl(
  drawing: ShapeObject,
  mediaAssets?: readonly MediaAsset[],
): { readonly dataUrl: string; readonly pad: number } | undefined {
  if (hasTrue3dEffects(drawing.effects)) {
    const w = Math.max(1, drawing.placement.width);
    const h = Math.max(1, drawing.placement.height);
    const geom = buildShapeSvgPaths(drawing.preset, w, h, drawing.adjustments);
    const rendered = renderDrawing3dToDataUrl({
      width: w,
      height: h,
      svgPaths: geom.paths.map(p => p.d),
      effects: drawing.effects!,
      ...(drawing.fill?.colorRgb !== undefined ? { baseColorRgb: drawing.fill.colorRgb } : {}),
      ...(drawing.opacity !== undefined ? { opacity: drawing.opacity } : {}),
    });
    if (rendered) return { dataUrl: rendered.dataUrl, pad: rendered.pad };
  }
  const spec = getShapeSvgFilterSpec(drawing.effects, drawing.outline?.sketch);
  const needsSvgFill = drawing.fill?.kind === 'texture' ||
    (drawing.fill?.kind === 'picture' && Boolean(mediaAssets?.some(m => m.id === drawing.fill?.mediaId)));
  if (!spec.active && !needsSvgFill) return undefined;

  const w = Math.max(1, drawing.placement.width);
  const h = Math.max(1, drawing.placement.height);
  const geom = buildShapeSvgPaths(drawing.preset, w, h, drawing.adjustments);
  const bounds = computeSvgPathsBounds(geom.paths, w, h);
  const overflow = Math.ceil(Math.max(0, -bounds.minX, -bounds.minY, bounds.maxX - w, bounds.maxY - h));
  const pad = (spec.active ? 24 : 0) + overflow;
  const parts: string[] = [];

  if (spec.active) {
    parts.push(buildSvgFilterDefXml(spec, -pad, -pad, w + pad * 2, h + pad * 2));
  }

  const { defsXml: fillDefsXml, fillAttr: resolvedFill } = buildShapeFillSvgDefs(drawing, mediaAssets);
  if (fillDefsXml) parts.push(fillDefsXml);

  const pathEls = geom.paths.map(p => {
    const fillAttr = !p.noFill ? resolvedFill : 'none';
    const strokeAttr = drawing.outline?.colorRgb && !p.noStroke
      ? `#${drawing.outline.colorRgb}`
      : 'none';
    const strokeW = drawing.outline?.width ?? 1.5;
    return `<path d="${p.d}" fill="${fillAttr}" stroke="${strokeAttr}" stroke-width="${strokeW}"/>`;
  }).join('');

  const groupAttrs = [
    spec.active ? 'filter="url(#fx)"' : '',
    drawing.opacity !== undefined && drawing.opacity < 1 ? `opacity="${Math.max(0, drawing.opacity)}"` : '',
  ].filter(Boolean).join(' ');

  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${w + pad * 2}" height="${h + pad * 2}" viewBox="${-pad} ${-pad} ${w + pad * 2} ${h + pad * 2}">` +
    (parts.length > 0 ? `<defs>${parts.join('')}</defs>` : '') +
    `<g${groupAttrs ? ` ${groupAttrs}` : ''}>${pathEls}</g>` +
    `</svg>`;
  return {
    dataUrl: `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`,
    pad,
  };
}

export function buildDrawingEffectImageDataUrl(
  drawing: ShapeObject | PictureObject,
  mediaImages?: ReadonlyMap<DocumentId, HTMLImageElement>,
  mediaAssets?: readonly MediaAsset[],
): { readonly dataUrl: string; readonly pad: number } | undefined {
  if (drawing.kind === 'shape') {
    return buildShapeEffectSvgDataUrl(drawing, mediaAssets);
  }
  if (!hasTrue3dEffects(drawing.effects)) {
    return buildPictureEffectSvgDataUrl(drawing, mediaAssets);
  }
  const w = Math.max(1, drawing.placement.width);
  const h = Math.max(1, drawing.placement.height);
  const img = mediaImages?.get(drawing.mediaId);
  const rendered = renderDrawing3dToDataUrl({
    width: w,
    height: h,
    svgPaths: [`M 0 0 L ${w} 0 L ${w} ${h} L 0 ${h} Z`],
    effects: drawing.effects!,
    ...(drawing.opacity !== undefined ? { opacity: drawing.opacity } : {}),
    ...(img && img.complete && img.naturalWidth > 0 ? { frontImage: img } : {}),
  });
  return rendered ? { dataUrl: rendered.dataUrl, pad: rendered.pad } : undefined;
}

function buildSizeMap(sheet: SheetDocument): {
  rowSize: (index: number) => number;
  colSize: (index: number) => number;
  hiddenRows: Set<number>;
  hiddenCols: Set<number>;
} {
  const defaultRowH = sheet.defaultRowHeight ?? pageSetupLimits.defaultPrintRowHeightPx;
  const defaultColW = sheet.defaultColumnWidth ?? pageSetupLimits.defaultPrintColumnWidthPx;
  const rowMap = new Map(sheet.rows.map(r => [r.index, r]));
  const colMap = new Map(sheet.columns.map(c => [c.index, c]));
  const hiddenRows = new Set(sheet.rows.filter(r => r.hidden).map(r => r.index));
  const hiddenCols = new Set(sheet.columns.filter(c => c.hidden).map(c => c.index));
  return {
    rowSize: (idx: number) => {
      const r = rowMap.get(idx);
      return r?.hidden ? 0 : (r?.size ?? defaultRowH);
    },
    colSize: (idx: number) => {
      const c = colMap.get(idx);
      return c?.hidden ? 0 : (c?.size ?? defaultColW);
    },
    hiddenRows,
    hiddenCols,
  };
}

function buildCoordOffsets(indices: readonly number[], sizeAt: (idx: number) => number): {
  offsets: Map<number, number>;
  total: number;
} {
  const offsets = new Map<number, number>();
  let cursor = 0;
  for (const idx of indices) {
    offsets.set(idx, cursor);
    cursor += sizeAt(idx);
  }
  return { offsets, total: cursor };
}

function anchorPointToContent(
  anchor: { readonly row: number; readonly column: number; readonly offsetX: number; readonly offsetY: number },
  rowOffsetPx: (r: number) => number,
  colOffsetPx: (c: number) => number,
  originRowPx: number,
  originColPx: number,
): { x: number; y: number } {
  return {
    x: colOffsetPx(anchor.column) - originColPx + anchor.offsetX,
    y: rowOffsetPx(anchor.row) - originRowPx + anchor.offsetY,
  };
}

function createAbsoluteOffsetFn(
  sheet: SheetDocument,
  axis: 'row' | 'col',
): (index: number) => number {
  const { rowSize, colSize } = buildSizeMap(sheet);
  const sizeAt = axis === 'row' ? rowSize : colSize;
  const defaultSize = axis === 'row'
    ? (sheet.defaultRowHeight ?? pageSetupLimits.defaultPrintRowHeightPx)
    : (sheet.defaultColumnWidth ?? pageSetupLimits.defaultPrintColumnWidthPx);
  const dims = axis === 'row' ? sheet.rows : sheet.columns;
  const customIndices = dims.map(d => d.index).sort((a, b) => a - b);
  return (index: number): number => {
    let total = (index - 1) * defaultSize;
    for (const ci of customIndices) {
      if (ci >= index) break;
      total += sizeAt(ci) - defaultSize;
    }
    return total;
  };
}

function drawThreePartText(
  ctx: CanvasRenderingContext2D,
  leftText: string,
  centerText: string,
  rightText: string,
  leftX: number,
  rightX: number,
  y: number,
  font: string,
): void {
  if (!leftText && !centerText && !rightText) return;
  ctx.save();
  ctx.font = font;
  ctx.fillStyle = '#000000';
  ctx.textBaseline = 'middle';
  if (leftText) {
    ctx.textAlign = 'left';
    ctx.fillText(leftText, leftX, y);
  }
  if (centerText) {
    ctx.textAlign = 'center';
    ctx.fillText(centerText, (leftX + rightX) / 2, y);
  }
  if (rightText) {
    ctx.textAlign = 'right';
    ctx.fillText(rightText, rightX, y);
  }
  ctx.restore();
}

const pivotPrintFillMap: Readonly<Record<string, string>> = {
  // Blue
  '1E4471': 'D9E1F2',
  '1A3B63': 'E9EDF4',
  '163150': 'D9E1F2',
  '1A2634': 'F2F4F8',
  '1C2836': 'EDF2F8',
  // Green
  '214E36': 'E2EFDA',
  '1C422E': 'EDF5E8',
  '173826': 'E2EFDA',
  '192920': 'F4F9F1',
  '1B2A21': 'EDF5E8',
  // Orange
  '693714': 'FCE4D6',
  '5A2F11': 'FDF0E8',
  '4B270E': 'FCE4D6',
  '2D2018': 'FEF7F2',
  '2E2118': 'FDF0E8',
  // Purple
  '462D66': 'EAE2F3',
  '3C2658': 'F2ECF8',
  '32204A': 'EAE2F3',
  '251E30': 'F8F5FC',
  '261F31': 'F2ECF8',
};

export function sanitizeStyleForPrint(
  style: CellStyle | undefined,
  blackAndWhite: boolean,
  isPivotCell = false,
  keepPivotButtonIndent = false,
): CellStyle | undefined {
  if (!style) return undefined;
  const { fillRgb: rawFill, fillDetails: prevDetails, indent: rawIndent, ...rest } = style;
  const mappedFill = isPivotCell && !blackAndWhite && rawFill !== undefined
    ? (pivotPrintFillMap[rawFill.toUpperCase()] ?? rawFill)
    : rawFill;
  const fillCheckStyle = mappedFill !== undefined ? { ...rest, fillRgb: mappedFill } : rest;
  const hasDarkFill = mappedFill !== undefined && !usesLightPaper(fillCheckStyle);
  const textRgb = resolvePrintInkColor(style.textRgb, 'text', blackAndWhite, hasDarkFill)?.replace(/^#/, '');
  const nextIndent = isPivotCell && !keepPivotButtonIndent && rawIndent !== undefined && rawIndent > 0
    ? rawIndent - 1
    : rawIndent;
  return {
    ...rest,
    ...(textRgb ? { textRgb } : {}),
    ...(!blackAndWhite && mappedFill !== undefined ? { fillRgb: mappedFill } : {}),
    ...(!blackAndWhite && prevDetails !== undefined ? { fillDetails: prevDetails } : {}),
    ...(nextIndent !== undefined && nextIndent > 0 ? { indent: nextIndent } : {}),
  };
}

function drawShapeTextRuns(
  ctx: CanvasRenderingContext2D,
  text: string,
  textStyle: DrawingTextStyle | undefined,
  textRuns: readonly DrawingTextRun[] | undefined,
  width: number,
  height: number,
  defaultFontFamily: string,
  blackAndWhite: boolean,
  textInsets?: { readonly top: number; readonly right: number; readonly bottom: number; readonly left: number },
): void {
  const padLeft = (textStyle?.padding?.left ?? 6) + (textInsets?.left ?? 0);
  const padRight = (textStyle?.padding?.right ?? 6) + (textInsets?.right ?? 0);
  const padTop = (textStyle?.padding?.top ?? 4) + (textInsets?.top ?? 0);
  const padBottom = (textStyle?.padding?.bottom ?? 4) + (textInsets?.bottom ?? 0);
  const maxWidth = Math.max(8, width - padLeft - padRight);
  const warpPreset = textStyle?.transform && textStyle.transform !== 'none'
    ? textTransformPresets.find(p => p.id === textStyle.transform && p.group === 'warp')
    : undefined;
  if (warpPreset && typeof document !== 'undefined') {
    const innerH = Math.max(8, height - padTop - padBottom);
    const warpCanvas = document.createElement('canvas');
    renderWarpedTextToCanvas(warpCanvas, {
      width: maxWidth,
      height: innerH,
      presetId: warpPreset.id,
      text,
      textStyle,
      textRuns,
      scale: 1,
      dpr: 2,
      defaultFontFamily,
      defaultColor: '#000000',
      blackAndWhite,
    });
    ctx.drawImage(warpCanvas, padLeft, padTop, maxWidth, innerH);
    return;
  }
  const align = textStyle?.align ?? 'center';
  const vAlign = textStyle?.verticalAlign ?? 'middle';

  const sourceRuns: readonly DrawingTextRun[] = textRuns?.length
    ? textRuns
    : [textStyle ? { text, style: textStyle } : { text }];

  interface StyledPiece {
    readonly text: string;
    readonly font: string;
    readonly sizePx: number;
    readonly color: string;
    readonly width: number;
  }

  const lines: StyledPiece[][] = [[]];
  const makeFont = (s?: DrawingTextStyle) => {
    const sizePx = (s?.fontSize ?? textStyle?.fontSize ?? 11) * (4 / 3);
    const weight = (s?.bold ?? textStyle?.bold) ? '700 ' : '';
    const italic = (s?.italic ?? textStyle?.italic) ? 'italic ' : '';
    const family = s?.fontFamily ?? textStyle?.fontFamily ?? defaultFontFamily;
    return { font: `${italic}${weight}${sizePx}px ${family}`, sizePx };
  };

  for (const run of sourceRuns) {
    const s = run.style;
    const { font, sizePx } = makeFont(s);
    const rawColor = s?.colorRgb ?? textStyle?.colorRgb;
    const color = blackAndWhite
      ? '#000000'
      : rawColor
        ? (rawColor.startsWith('#') ? rawColor : `#${rawColor}`)
        : '#000000';
    ctx.font = font;

    const segments = run.text.replace(/\r\n?/g, '\n').split('\n');
    for (let si = 0; si < segments.length; si++) {
      if (si > 0) lines.push([]);
      const seg = segments[si]!;
      if (!seg) continue;
      // Split preserving trailing spaces so word wrapping keeps spacing intact
      const tokens = seg.match(/\S+\s*|\s+/g) ?? [];
      for (const token of tokens) {
        const currentLine = lines[lines.length - 1]!;
        const currentW = currentLine.reduce((sum, p) => sum + p.width, 0);
        const tokenW = ctx.measureText(token).width;
        if (currentLine.length > 0 && currentW + tokenW > maxWidth && token.trim().length > 0) {
          lines.push([]);
        }
        const target = lines[lines.length - 1]!;
        const trimmed = target.length === 0 ? token.replace(/^\s+/, '') : token;
        if (!trimmed) continue;
        target.push({ text: trimmed, font, sizePx, color, width: ctx.measureText(trimmed).width });
      }
    }
  }

  const lineHeights = lines.map(line =>
    Math.max(...line.map(p => p.sizePx * 1.25), (textStyle?.fontSize ?? 11) * (4 / 3) * 1.25),
  );
  const totalHeight = lineHeights.reduce((sum, lh) => sum + lh, 0);
  const innerH = Math.max(1, height - padTop - padBottom);
  let y = vAlign === 'top'
    ? padTop
    : vAlign === 'bottom'
      ? Math.max(padTop, height - padBottom - totalHeight)
      : padTop + (innerH - totalHeight) / 2;

  ctx.textAlign = 'left';
  ctx.textBaseline = 'middle';

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]!;
    const lh = lineHeights[i]!;
    const lineW = line.reduce((sum, p) => sum + p.width, 0);
    let x = align === 'left'
      ? padLeft
      : align === 'right'
        ? width - padRight - lineW
        : padLeft + (maxWidth - lineW) / 2;
    const midY = y + lh / 2;
    for (const piece of line) {
      ctx.font = piece.font;
      ctx.fillStyle = piece.color;
      ctx.fillText(piece.text, x, midY);
      x += piece.width;
    }
    y += lh;
  }
}

const emojiGlyphPattern = /\p{Extended_Pictographic}/u;

function hasColorEmoji(text: string | undefined): boolean {
  return !!text && emojiGlyphPattern.test(text);
}

/**
 * Renders one PrintJobPage onto a Canvas 2D surface as crisp white paper with high-DPI scaling.
 */
export function renderPrintPageToCanvas(
  canvas: HTMLCanvasElement,
  page: PrintJobPage,
  renderContext: PrintRenderContext,
  dpr = typeof window !== 'undefined' ? Math.max(window.devicePixelRatio || 1, 2) : 2,
): void {
  const { pagination, resolvedSetup, sheet, pageSpec } = page;
  const ppi = pageSetupLimits.pixelsPerInch;
  const paperW = pagination.paperWidthPx;
  const paperH = pagination.paperHeightPx;
  const targetW = Math.max(1, Math.round(paperW * dpr));
  const targetH = Math.max(1, Math.round(paperH * dpr));
  if (canvas.width !== targetW) canvas.width = targetW;
  if (canvas.height !== targetH) canvas.height = targetH;

  const ctx = canvas.getContext('2d');
  if (!ctx) return;
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);

  // Pure white paper background
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, paperW, paperH);

  const fontFamily = "'Segoe UI', system-ui, -apple-system, sans-serif";
  const defaultCellFont: DefaultCellFont | undefined =
    renderContext.workbook.defaultFontFamily || renderContext.workbook.defaultFontSize !== undefined
      ? {
          ...(renderContext.workbook.defaultFontFamily ? { fontFamily: renderContext.workbook.defaultFontFamily } : {}),
          ...(renderContext.workbook.defaultFontSize !== undefined ? { fontSize: renderContext.workbook.defaultFontSize } : {}),
        }
      : undefined;
  const marginLeft = resolvedSetup.margins.left * ppi;
  const marginRight = resolvedSetup.margins.right * ppi;
  const marginTop = resolvedSetup.margins.top * ppi;
  const marginBottom = resolvedSetup.margins.bottom * ppi;
  const contentBoxW = Math.max(1, paperW - marginLeft - marginRight);
  const contentBoxH = Math.max(1, paperH - marginTop - marginBottom);

  const blackAndWhite = resolvedSetup.sheetOptions.draftQuality || resolvedSetup.sheetOptions.blackAndWhite;

  // Header & Footer
  const hf = resolveHeaderFooterForPage(resolvedSetup, page, renderContext.fileName, renderContext.date, renderContext.userName);
  const hfScale = resolvedSetup.headerFooter?.scaleWithDoc === false ? 1 : pagination.scale;
  const hfFontSize = Math.max(7, Math.min(18, 11 * hfScale));
  const hfFont = `${hfFontSize}px ${fontFamily}`;
  const hfAlignWithMargins = resolvedSetup.headerFooter?.alignWithMargins !== false;
  const hfLeftX = hfAlignWithMargins ? marginLeft : 0.3 * ppi;
  const hfRightX = hfAlignWithMargins ? paperW - marginRight : paperW - 0.3 * ppi;
  const hfHasEmoji = blackAndWhite && hasColorEmoji(
    hf.headerLeft + hf.headerCenter + hf.headerRight + hf.footerLeft + hf.footerCenter + hf.footerRight,
  );
  if (hfHasEmoji) {
    ctx.save();
    ctx.filter = 'grayscale(100%)';
  }
  drawThreePartText(
    ctx,
    hf.headerLeft,
    hf.headerCenter,
    hf.headerRight,
    hfLeftX,
    hfRightX,
    resolvedSetup.margins.header * ppi,
    hfFont,
  );
  drawThreePartText(
    ctx,
    hf.footerLeft,
    hf.footerCenter,
    hf.footerRight,
    hfLeftX,
    hfRightX,
    paperH - resolvedSetup.margins.footer * ppi,
    hfFont,
  );
  if (hfHasEmoji) {
    ctx.restore();
  }

  const drawMarginGuides = () => {
    if (!renderContext.showMargins) return;
    ctx.save();
    ctx.strokeStyle = 'rgba(0, 120, 212, 0.55)';
    ctx.lineWidth = 1;
    ctx.setLineDash([4, 3]);
    ctx.beginPath();
    ctx.moveTo(marginLeft, 0);
    ctx.lineTo(marginLeft, paperH);
    ctx.moveTo(paperW - marginRight, 0);
    ctx.lineTo(paperW - marginRight, paperH);
    ctx.moveTo(0, marginTop);
    ctx.lineTo(paperW, marginTop);
    ctx.moveTo(0, paperH - marginBottom);
    ctx.lineTo(paperW, paperH - marginBottom);
    const headerY = resolvedSetup.margins.header * ppi;
    const footerY = paperH - resolvedSetup.margins.footer * ppi;
    ctx.moveTo(0, headerY);
    ctx.lineTo(paperW, headerY);
    ctx.moveTo(0, footerY);
    ctx.lineTo(paperW, footerY);
    ctx.stroke();
    ctx.restore();
  };

  if (isChartSheet(sheet)) {
    const chart = (renderContext.workbook.charts ?? []).find(c => c.placement.sheetId === sheet.id);
    if (chart) {
      const img = renderContext.chartImages?.get(chart.id);
      if (img && img.complete && img.naturalWidth > 0) {
        const aspect = img.naturalWidth / Math.max(1, img.naturalHeight);
        let drawW = contentBoxW;
        let drawH = drawW / aspect;
        if (drawH > contentBoxH) {
          drawH = contentBoxH;
          drawW = drawH * aspect;
        }
        const drawX = marginLeft + (contentBoxW - drawW) / 2;
        const drawY = marginTop + (contentBoxH - drawH) / 2;
        if (blackAndWhite) {
          ctx.save();
          ctx.filter = 'grayscale(100%)';
          ctx.drawImage(img, drawX, drawY, drawW, drawH);
          ctx.restore();
        } else {
          ctx.drawImage(img, drawX, drawY, drawW, drawH);
        }
      } else {
        ctx.save();
        ctx.strokeStyle = '#999999';
        ctx.lineWidth = 1;
        ctx.strokeRect(marginLeft, marginTop, contentBoxW, contentBoxH);
        ctx.fillStyle = '#000000';
        ctx.font = `14px ${fontFamily}`;
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(chart.elements.title?.text || chart.name, marginLeft + contentBoxW / 2, marginTop + contentBoxH / 2);
        ctx.restore();
      }
    }
    drawMarginGuides();
    return;
  }

  if (page.commentsPage) {
    ctx.save();
    ctx.beginPath();
    ctx.rect(marginLeft, marginTop, contentBoxW, contentBoxH);
    ctx.clip();
    if (blackAndWhite && page.commentsPage.some(c => hasColorEmoji(c.author) || hasColorEmoji(c.text))) {
      ctx.filter = 'grayscale(100%)';
    }
    ctx.fillStyle = '#000000';
    ctx.font = `11px ${fontFamily}`;
    ctx.textBaseline = 'top';
    let y = marginTop + 4;
    const lineH = 15;
    const labelRightX = marginLeft + Math.ceil(ctx.measureText('Comment:').width) + 6;
    const valueX = labelRightX + 6;
    const maxValueW = Math.max(40, marginLeft + contentBoxW - valueX);
    for (const comment of page.commentsPage) {
      if (y > marginTop + contentBoxH) break;
      ctx.textAlign = 'right';
      ctx.fillText('Cell:', labelRightX, y);
      ctx.textAlign = 'left';
      ctx.fillText(commentCellRef(comment.row, comment.column), valueX, y, maxValueW);
      y += lineH;

      if (y > marginTop + contentBoxH) break;
      ctx.textAlign = 'right';
      ctx.fillText('Comment:', labelRightX, y);
      ctx.textAlign = 'left';
      if (comment.author) {
        ctx.fillText(`${comment.author}:`, valueX, y, maxValueW);
        y += lineH;
      }

      const paragraphs = (comment.text || '').split('\n');
      for (const para of paragraphs) {
        if (y > marginTop + contentBoxH) break;
        if (!para) {
          y += lineH;
          continue;
        }
        const words = para.split(/\s+/);
        let line = '';
        for (const word of words) {
          const candidate = line ? `${line} ${word}` : word;
          if (line && ctx.measureText(candidate).width > maxValueW) {
            ctx.fillText(line, valueX, y);
            y += lineH;
            line = word;
            if (y > marginTop + contentBoxH) break;
          } else {
            line = candidate;
          }
        }
        if (line && y <= marginTop + contentBoxH) {
          ctx.fillText(line, valueX, y);
          y += lineH;
        }
      }
      y += lineH;
    }
    ctx.restore();
    drawMarginGuides();
    return;
  }

  // Visible rows & columns for this page (including repeat titles)
  const { rowSize, colSize, hiddenRows, hiddenCols } = buildSizeMap(sheet);
  const rowIndices = buildPageAxisIndices(pageSpec.extent.row, pageSpec.extent.rows, pageSpec.repeatRows, hiddenRows);
  const colIndices = buildPageAxisIndices(pageSpec.extent.column, pageSpec.extent.columns, pageSpec.repeatColumns, hiddenCols);
  const rowLayout = buildCoordOffsets(rowIndices, rowSize);
  const colLayout = buildCoordOffsets(colIndices, colSize);

  const printHeadings = resolvedSetup.sheetOptions.printHeadings;
  const draftQuality = resolvedSetup.sheetOptions.draftQuality;
  const printGridlines = !draftQuality && resolvedSetup.sheetOptions.printGridlines;
  const cellErrorsAs = resolvedSetup.sheetOptions.cellErrorsAs;
  const printComments = resolvedSetup.sheetOptions.printComments;
  const headingW = printHeadings ? 44 : 0;
  const headingH = printHeadings ? 24 : 0;
  const scale = pagination.scale;

  const drawnBlockW = (headingW + colLayout.total) * scale;
  const drawnBlockH = (headingH + rowLayout.total) * scale;
  const offsetX = resolvedSetup.sheetOptions.centerHorizontally
    ? marginLeft + Math.max(0, (contentBoxW - drawnBlockW) / 2)
    : marginLeft;
  const offsetY = resolvedSetup.sheetOptions.centerVertically
    ? marginTop + Math.max(0, (contentBoxH - drawnBlockH) / 2)
    : marginTop;

  ctx.save();
  ctx.beginPath();
  ctx.rect(marginLeft, marginTop, contentBoxW, contentBoxH);
  ctx.clip();

  ctx.translate(offsetX, offsetY);
  ctx.scale(scale, scale);

  // Optional row/column headings
  if (printHeadings) {
    ctx.fillStyle = '#f2f2f2';
    ctx.fillRect(0, 0, headingW + colLayout.total, headingH);
    ctx.fillRect(0, headingH, headingW, rowLayout.total);
    ctx.strokeStyle = '#999999';
    ctx.lineWidth = 1 / scale;
    ctx.font = `11px ${fontFamily}`;
    ctx.fillStyle = '#000000';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';

    ctx.strokeRect(0, 0, headingW, headingH);
    for (const c of colIndices) {
      const cx = headingW + colLayout.offsets.get(c)!;
      const cw = colSize(c);
      ctx.strokeRect(cx, 0, cw, headingH);
      ctx.fillText(columnName(c), cx + cw / 2, headingH / 2);
    }
    for (const r of rowIndices) {
      const ry = headingH + rowLayout.offsets.get(r)!;
      const rh = rowSize(r);
      ctx.strokeRect(0, ry, headingW, rh);
      ctx.fillText(String(r), headingW / 2, ry + rh / 2);
    }
  }

  // Worksheet cells area
  ctx.save();
  ctx.translate(headingW, headingH);

  const tables: readonly WorkbookName[] = (renderContext.workbook.names ?? []).filter(
    n => n.isTable && !n.area.invalid && n.area.sheetId === sheet.id,
  );
  const cfResult = renderContext.conditionalFormatsBySheet?.get(sheet.id);
  const sparkResult = renderContext.sparklinesBySheet?.get(sheet.id);
  const separator = renderContext.separator ?? ',';

  // Gridlines
  if (printGridlines) {
    ctx.strokeStyle = '#d0d0d0';
    ctx.lineWidth = Math.max(0.5, 1 / scale);
    ctx.beginPath();
    ctx.moveTo(0, 0);
    ctx.lineTo(colLayout.total, 0);
    ctx.moveTo(0, 0);
    ctx.lineTo(0, rowLayout.total);
    for (const r of rowIndices) {
      const y = rowLayout.offsets.get(r)! + rowSize(r);
      ctx.moveTo(0, y);
      ctx.lineTo(colLayout.total, y);
    }
    for (const c of colIndices) {
      const x = colLayout.offsets.get(c)! + colSize(c);
      ctx.moveTo(x, 0);
      ctx.lineTo(x, rowLayout.total);
    }
    ctx.stroke();
  }

  const rowBlockersMap = getSheetRowBlockers(sheet);
  const rowMergesMap = getSheetRowMerges(sheet);
  const drawnMerges = new Set<CellExtent>();
  const printablePivots = (renderContext.workbook.pivots ?? []).filter(p => p.target.sheetId === sheet.id && p.extent);
  const buttonPivotIds = new Set(
    printablePivots
      .filter(p => p.printExpandCollapseButtons === true && p.showButtons !== false)
      .map(p => p.id),
  );
  const borderedEntries: {
    cellStyle: CellStyle;
    rect: { x: number; y: number; width: number; height: number };
  }[] = [];
  const textEntries: {
    cell: CellDocument;
    row: number;
    column: number;
    isMerged: boolean;
    printStyle: CellStyle | undefined;
    rect: { x: number; y: number; width: number; height: number };
    icon: ReturnType<NonNullable<typeof cfResult>['get']> extends infer T ? (T extends { icon?: infer I } ? I : undefined) : undefined;
    text: string;
    clipLeftOverride?: number;
    clipRightOverride?: number;
    clipTopOverride?: number;
    clipBottomOverride?: number;
  }[] = [];

  for (const r of rowIndices) {
    const rowY = rowLayout.offsets.get(r)!;
    const rh = rowSize(r);
    const rowStyle = findRowStyle(sheet, r);

    for (const c of colIndices) {
      const colX = colLayout.offsets.get(c)!;
      const cw = colSize(c);
      const merge = mergeAt(sheet, r, c);
      if (merge) {
        if (drawnMerges.has(merge)) continue;
        drawnMerges.add(merge);
      }

      const cellPoint = merge ?? { row: r, column: c };
      const cell: CellDocument | undefined = findCell(sheet, cellPoint);
      const authoredStyle = cell?.style !== undefined
        ? cell.style
        : (merge ? findRowStyle(sheet, cellPoint.row) : rowStyle) ?? findColumnStyle(sheet, cellPoint.column);
      const tableStyle = effectiveCellStyle(authoredStyle, cellPoint, tables, renderContext.workbook.theme, renderContext.workbook.customTableStyles);
      const cf = cfResult?.get(cellPoint.row, cellPoint.column);
      const effectiveRaw = applyConditionalFormatStyle(tableStyle, cf);
      const keepBtnIndent = cell?.spillKind === 'pivot' && cell.spillOwner !== undefined && buttonPivotIds.has(cell.spillOwner);
      const printStyle = sanitizeStyleForPrint(effectiveRaw, blackAndWhite, cell?.spillKind === 'pivot', keepBtnIndent);

      let width = cw;
      let height = rh;
      let textRect = { x: colX, y: rowY, width, height };
      let isPartialMerge = false;
      if (merge) {
        width = 0;
        height = 0;
        let offsetBeforeX = 0;
        let offsetBeforeY = 0;
        let fullWidth = 0;
        let fullHeight = 0;
        for (let mc = merge.column; mc < merge.column + merge.columns; mc++) {
          const sz = colSize(mc);
          fullWidth += sz;
          if (mc < c) offsetBeforeX += sz;
          if (colLayout.offsets.has(mc)) width += sz;
        }
        for (let mr = merge.row; mr < merge.row + merge.rows; mr++) {
          const sz = rowSize(mr);
          fullHeight += sz;
          if (mr < r) offsetBeforeY += sz;
          if (rowLayout.offsets.has(mr)) height += sz;
        }
        if (width <= 0 || height <= 0) continue;
        if (offsetBeforeX > 0 || offsetBeforeY > 0 || fullWidth !== width || fullHeight !== height) {
          isPartialMerge = true;
          textRect = { x: colX - offsetBeforeX, y: rowY - offsetBeforeY, width: fullWidth, height: fullHeight };
        }
      }

      const rect = { x: colX, y: rowY, width, height };

      // Fill
      if (!blackAndWhite && printStyle) {
        drawCellFill(ctx, printStyle, rect.x, rect.y, rect.width, rect.height, 1);
      }

      // Conditional formatting Data Bar
      if (cf?.dataBar) {
        drawDataBar(ctx, cf.dataBar, rect, 1, false, blackAndWhite);
      }

      // Borders collected for crisp post-fill stroke
      if (effectiveRaw && (effectiveRaw.borders || effectiveRaw.borderDetails)) {
        borderedEntries.push({ cellStyle: effectiveRaw, rect });
      }

      // Sparkline
      const sparkline = sparkResult?.get(cellPoint.row, cellPoint.column);
      if (sparkline) {
        drawSparkline(ctx, sparkline, rect, 1, false, blackAndWhite);
        continue;
      }

      // Defer text so overflowing text paints on top of adjacent empty cells' fills
      if (cell) {
        const formatted = presentCell(cell, false, separator, printStyle?.numberFormat);
        let cellText = formatted.text;
        const isError = cell.cache?.kind === 'error';
        if (isError && cellErrorsAs !== 'displayed') {
          cellText = cellErrorsAs === 'blank' ? '' : cellErrorsAs === 'dash' ? '--' : '#N/A';
        }
        if (cellText) {
          textEntries.push({
            cell,
            row: cellPoint.row,
            column: cellPoint.column,
            isMerged: !!merge,
            printStyle,
            rect: isPartialMerge ? textRect : rect,
            icon: draftQuality ? undefined : cf?.icon,
            text: cellText,
            ...(isPartialMerge && {
              clipLeftOverride: rect.x,
              clipRightOverride: rect.x + rect.width,
              clipTopOverride: rect.y,
              clipBottomOverride: rect.y + rect.height,
            }),
          });
        }
      }
    }
  }

  // Cross-page overflowing cell text (left/right neighbors spilling onto this page)
  const firstPageCol = pageSpec.extent.column;
  const lastPageCol = pageSpec.extent.column + pageSpec.extent.columns - 1;
  const dataStartX = colLayout.offsets.get(firstPageCol) ?? 0;

  for (const r of rowIndices) {
    const rowY = rowLayout.offsets.get(r)!;
    const rh = rowSize(r);
    const rowStyle = findRowStyle(sheet, r);
    const blockers = rowBlockersMap.get(r);
    if (!blockers || blockers.length === 0) continue;
    const merges = rowMergesMap.get(r);

    // Left-side overflow onto this page
    if (firstPageCol > 1 && colLayout.offsets.has(firstPageCol)) {
      let leftCell: CellDocument | undefined;
      for (const b of blockers) {
        if (b.column < firstPageCol && (!leftCell || b.column > leftCell.column)) {
          leftCell = b;
        }
      }
      if (leftCell) {
        const blockedByMerge = merges?.some(m =>
          m.column <= firstPageCol - 1 && m.column + m.columns - 1 >= leftCell!.column,
        ) ?? false;
        if (!blockedByMerge) {
          const authoredStyle = leftCell.style !== undefined
            ? leftCell.style
            : rowStyle ?? findColumnStyle(sheet, leftCell.column);
          const tableStyle = effectiveCellStyle(authoredStyle, leftCell, tables, renderContext.workbook.theme, renderContext.workbook.customTableStyles);
          const cf = cfResult?.get(leftCell.row, leftCell.column);
          const effectiveRaw = applyConditionalFormatStyle(tableStyle, cf);
          const printStyle = sanitizeStyleForPrint(effectiveRaw, blackAndWhite, leftCell.spillKind === 'pivot');
          const valueKind = leftCell.cache?.kind ?? leftCell.content.kind;
          const dir = canCellOverflow(printStyle, valueKind, false, false);
          if (dir === 'left' || dir === 'center') {
            const formatted = presentCell(leftCell, false, separator, printStyle?.numberFormat);
            let cellText = formatted.text;
            const isError = leftCell.cache?.kind === 'error';
            if (isError && cellErrorsAs !== 'displayed') {
              cellText = cellErrorsAs === 'blank' ? '' : cellErrorsAs === 'dash' ? '--' : '#N/A';
            }
            if (cellText) {
              let distPx = 0;
              for (let k = leftCell.column; k < firstPageCol; k++) {
                if (!hiddenCols.has(k)) distPx += colSize(k);
              }
              textEntries.push({
                cell: leftCell,
                row: leftCell.row,
                column: leftCell.column,
                isMerged: false,
                printStyle,
                rect: { x: dataStartX - distPx, y: rowY, width: colSize(leftCell.column), height: rh },
                icon: undefined,
                text: cellText,
                clipLeftOverride: dataStartX,
              });
            }
          }
        }
      }
    }

    // Right-side overflow onto this page
    let rightCell: CellDocument | undefined;
    for (const b of blockers) {
      if (b.column > lastPageCol && (!rightCell || b.column < rightCell.column)) {
        rightCell = b;
      }
    }
    if (rightCell) {
      const blockedByMerge = merges?.some(m =>
        m.column <= rightCell!.column && m.column + m.columns - 1 >= lastPageCol + 1,
      ) ?? false;
      if (!blockedByMerge) {
        const authoredStyle = rightCell.style !== undefined
          ? rightCell.style
          : rowStyle ?? findColumnStyle(sheet, rightCell.column);
        const tableStyle = effectiveCellStyle(authoredStyle, rightCell, tables, renderContext.workbook.theme, renderContext.workbook.customTableStyles);
        const cf = cfResult?.get(rightCell.row, rightCell.column);
        const effectiveRaw = applyConditionalFormatStyle(tableStyle, cf);
        const printStyle = sanitizeStyleForPrint(effectiveRaw, blackAndWhite, rightCell.spillKind === 'pivot');
        const valueKind = rightCell.cache?.kind ?? rightCell.content.kind;
        const dir = canCellOverflow(printStyle, valueKind, false, false);
        if (dir === 'right' || dir === 'center') {
          const formatted = presentCell(rightCell, false, separator, printStyle?.numberFormat);
          let cellText = formatted.text;
          const isError = rightCell.cache?.kind === 'error';
          if (isError && cellErrorsAs !== 'displayed') {
            cellText = cellErrorsAs === 'blank' ? '' : cellErrorsAs === 'dash' ? '--' : '#N/A';
          }
          if (cellText) {
            let distPx = 0;
            for (let k = lastPageCol + 1; k < rightCell.column; k++) {
              if (!hiddenCols.has(k)) distPx += colSize(k);
            }
            textEntries.push({
              cell: rightCell,
              row: rightCell.row,
              column: rightCell.column,
              isMerged: false,
              printStyle,
              rect: { x: colLayout.total + distPx, y: rowY, width: colSize(rightCell.column), height: rh },
              icon: undefined,
              text: cellText,
              clipRightOverride: colLayout.total,
            });
          }
        }
      }
    }
  }

  // Deferred text pass with overflow into empty adjacent cells
  for (const entry of textEntries) {
    const { cell, row, column, isMerged, printStyle, rect, icon, text, clipLeftOverride, clipRightOverride, clipTopOverride, clipBottomOverride } = entry;
    const valueKind = cell.cache?.kind ?? cell.content.kind;
    let clipLeft = rect.x;
    let clipRight = rect.x + rect.width;
    const overflowDir = cell.spillKind === 'pivot' ? undefined : canCellOverflow(printStyle, valueKind, isMerged, false);
    if (overflowDir) {
      const blockers = rowBlockersMap.get(row);
      const merges = rowMergesMap.get(row);
      if (overflowDir === 'left' || overflowDir === 'center') {
        let rightBlockerCol: number | undefined;
        if (blockers) {
          for (const b of blockers) {
            if (b.column > column && (rightBlockerCol === undefined || b.column < rightBlockerCol)) {
              rightBlockerCol = b.column;
            }
          }
        }
        if (merges) {
          for (const m of merges) {
            if (m.column > column && (rightBlockerCol === undefined || m.column < rightBlockerCol)) {
              rightBlockerCol = m.column;
            }
          }
        }
        if (rightBlockerCol !== undefined) {
          const bx = colLayout.offsets.get(rightBlockerCol);
          clipRight = bx !== undefined ? Math.min(colLayout.total, bx) : colLayout.total;
        } else {
          clipRight = colLayout.total;
        }
      }
      if (overflowDir === 'right' || overflowDir === 'center') {
        let leftBlockerEnd: number | undefined;
        if (blockers) {
          for (const b of blockers) {
            if (b.column < column && (leftBlockerEnd === undefined || b.column > leftBlockerEnd)) {
              leftBlockerEnd = b.column;
            }
          }
        }
        if (merges) {
          for (const m of merges) {
            const mEnd = m.column + m.columns - 1;
            if (mEnd < column && (leftBlockerEnd === undefined || mEnd > leftBlockerEnd)) {
              leftBlockerEnd = mEnd;
            }
          }
        }
        if (leftBlockerEnd !== undefined) {
          const bx = colLayout.offsets.get(leftBlockerEnd);
          clipLeft = bx !== undefined ? Math.max(dataStartX, bx + colSize(leftBlockerEnd)) : dataStartX;
        } else {
          clipLeft = dataStartX;
        }
      }
    }
    if (clipLeftOverride !== undefined) clipLeft = clipLeftOverride;
    if (clipRightOverride !== undefined) clipRight = clipRightOverride;
    const clipTop = clipTopOverride !== undefined ? clipTopOverride : rect.y;
    const clipBottom = clipBottomOverride !== undefined ? clipBottomOverride : rect.y + rect.height;
    ctx.save();
    ctx.beginPath();
    ctx.rect(clipLeft, clipTop, Math.max(0, clipRight - clipLeft), Math.max(0, clipBottom - clipTop));
    ctx.clip();
    if (icon) {
      const iconSize = Math.min(14, Math.max(8, rect.height - 6));
      drawConditionalIcon(ctx, icon, rect.x + 3, rect.y + (rect.height - iconSize) / 2, iconSize, false, blackAndWhite);
    }
    const hasDarkFill = printStyle?.fillRgb !== undefined && !usesLightPaper(printStyle);
    const ink = resolvePrintInkColor(printStyle?.textRgb, 'text', blackAndWhite, hasDarkFill) ?? '#000000';
    ctx.fillStyle = ink;
    const richOptions: RichTextDrawOptions | undefined =
      cell.content.kind === 'text' && cell.richText?.length && text === cell.content.value
        ? {
            runs: cell.richText.map(run => {
              const adaptedColor = run.style?.textRgb
                ? resolvePrintInkColor(run.style.textRgb, 'text', blackAndWhite, hasDarkFill)?.replace(/^#/, '')
                : undefined;
              return adaptedColor !== undefined && run.style
                ? { ...run, style: { ...run.style, textRgb: adaptedColor } }
                : run;
            }),
            defaultColor: ink,
            forcedColors: blackAndWhite,
          }
        : undefined;
    if (blackAndWhite && hasColorEmoji(text)) {
      ctx.filter = 'grayscale(100%)';
    }
    drawAlignedText(
      ctx,
      text,
      printStyle,
      fontFamily,
      1,
      rect,
      valueKind,
      undefined,
      undefined,
      richOptions,
      defaultCellFont,
    );
    ctx.restore();
  }

  // PivotTable printing options: repeated outer row labels on continuation pages & expand/collapse buttons
  if (printablePivots.length > 0 && pageSpec.rowPageIndex > 0) {
    const firstBodyRow = pageSpec.extent.row;
    const firstBodyY = rowLayout.offsets.get(firstBodyRow);
    const firstBodyH = rowSize(firstBodyRow);
    if (firstBodyY !== undefined && firstBodyH > 0) {
      for (const pivot of printablePivots) {
        if (!pivot.repeatRowLabelsOnPrint || !pivot.extent) continue;
        const pivotEndRow = pivot.extent.row + pivot.extent.rows - 1;
        if (firstBodyRow <= pivot.target.row || firstBodyRow > pivotEndRow) continue;
        const valuesInRows = pivot.valuesInRows === true;
        const hasMultipleValues = pivot.values.length > 1;
        const labelCols = pivot.rows.length === 0 && !(valuesInRows && hasMultipleValues)
          ? 0
          : (pivot.reportLayout === 'compact' ? 1 : pivot.rows.length + (valuesInRows && hasMultipleValues ? 1 : 0));
        if (labelCols <= 0) continue;
        for (let offset = 0; offset < labelCols; offset++) {
          const col = pivot.target.column + offset;
          const colX = colLayout.offsets.get(col);
          const colW = colSize(col);
          if (colX === undefined || colW <= 0) continue;
          const existing = findCell(sheet, { row: firstBodyRow, column: col });
          const hasText = existing && (
            (existing.content.kind === 'text' && existing.content.value.trim().length > 0) ||
            existing.content.kind === 'number' ||
            existing.content.kind === 'boolean' ||
            (existing.cache !== undefined && existing.cache.kind !== 'error')
          );
          if (hasText) continue;
          for (let r = firstBodyRow - 1; r > pivot.target.row; r--) {
            const candidate = findCell(sheet, { row: r, column: col });
            if (candidate && candidate.content.kind === 'text' && candidate.content.value.trim().length > 0) {
              const eff = effectiveCellStyle(candidate.style, { row: r, column: col }, []);
              const printStyle = sanitizeStyleForPrint(eff, blackAndWhite, true);
              const rect = { x: dataStartX + colX, y: headingH + firstBodyY, width: colW, height: firstBodyH };
              ctx.save();
              ctx.beginPath();
              ctx.rect(rect.x, rect.y, rect.width, rect.height);
              ctx.clip();
              ctx.fillStyle = resolvePrintInkColor(printStyle?.textRgb, 'text', blackAndWhite, false) ?? '#000000';
              if (blackAndWhite && hasColorEmoji(candidate.content.value)) {
                ctx.filter = 'grayscale(100%)';
              }
              drawAlignedText(
                ctx,
                candidate.content.value,
                printStyle,
                fontFamily,
                1,
                rect,
                'text',
                undefined,
                undefined,
                undefined,
                defaultCellFont,
              );
              ctx.restore();
              break;
            }
          }
        }
      }
    }
  }

  if (buttonPivotIds.size > 0) {
    const overlays = computePivotOverlays(renderContext.workbook, sheet.id);
    for (const overlay of overlays) {
      if (!buttonPivotIds.has(overlay.pivotId)) continue;
      for (const toggle of overlay.toggles) {
        const rx = colLayout.offsets.get(toggle.column);
        const ry = rowLayout.offsets.get(toggle.row);
        if (rx === undefined || ry === undefined) continue;
        const cw = colSize(toggle.column);
        const ch = rowSize(toggle.row);
        if (cw <= 0 || ch <= 0) continue;
        const boxSize = 9;
        const indentPx = Math.max(0, toggle.level) * 10;
        const bx = dataStartX + rx + 2 + indentPx;
        const by = headingH + ry + (ch - boxSize) / 2;
        if (bx + boxSize > dataStartX + rx + cw) continue;
        ctx.save();
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(bx, by, boxSize, boxSize);
        ctx.strokeStyle = '#444444';
        ctx.lineWidth = 0.85;
        ctx.strokeRect(bx, by, boxSize, boxSize);
        ctx.beginPath();
        ctx.moveTo(bx + 2, by + boxSize / 2);
        ctx.lineTo(bx + boxSize - 2, by + boxSize / 2);
        if (toggle.collapsed) {
          ctx.moveTo(bx + boxSize / 2, by + 2);
          ctx.lineTo(bx + boxSize / 2, by + boxSize - 2);
        }
        ctx.stroke();
        ctx.restore();
      }
    }
  }

  // Borders
  for (const entry of borderedEntries) {
    const borders = cellBorders(entry.cellStyle);
    const { x, y, width, height } = entry.rect;
    if (borders.top) {
      drawBorder(ctx, borders.top, x, y, x + width, y, 1, '#000000', blackAndWhite);
    }
    if (borders.bottom) {
      drawBorder(ctx, borders.bottom, x, y + height, x + width, y + height, 1, '#000000', blackAndWhite);
    }
    if (borders.left) {
      drawBorder(ctx, borders.left, x, y, x, y + height, 1, '#000000', blackAndWhite);
    }
    if (borders.right) {
      drawBorder(ctx, borders.right, x + width, y, x + width, y + height, 1, '#000000', blackAndWhite);
    }
    if (borders.diagonalDown) {
      drawBorder(ctx, borders.diagonalDown, x, y, x + width, y + height, 1, '#000000', blackAndWhite);
    }
    if (borders.diagonalUp) {
      drawBorder(ctx, borders.diagonalUp, x, y + height, x + width, y, 1, '#000000', blackAndWhite);
    }
  }

  // Floating objects clipped to the printable cells area (skipped in Draft quality)
  if (!draftQuality) {
  ctx.save();
  ctx.beginPath();
  ctx.rect(0, 0, colLayout.total, rowLayout.total);
  ctx.clip();

  const rowAbsOffset = createAbsoluteOffsetFn(sheet, 'row');
  const colAbsOffset = createAbsoluteOffsetFn(sheet, 'col');
  const originRowPx = rowAbsOffset(pageSpec.extent.row);
  const originColPx = colAbsOffset(pageSpec.extent.column);

  // Drawings (Pictures, Shapes, Connectors)
  const sheetDrawings = (renderContext.workbook.drawings ?? [])
    .filter(d => d.placement.sheetId === sheet.id && !d.hidden)
    .sort((a, b) => (a.placement.zIndex ?? 0) - (b.placement.zIndex ?? 0));
  for (const drawing of sheetDrawings) {
    const pos = anchorPointToContent(
      {
        row: drawing.placement.row,
        column: drawing.placement.column,
        offsetX: drawing.placement.offsetX,
        offsetY: drawing.placement.offsetY,
      },
      rowAbsOffset,
      colAbsOffset,
      originRowPx,
      originColPx,
    );
    const w = drawing.placement.width;
    const h = drawing.placement.height;
    const cullPad = !blackAndWhite ? (renderContext.drawingImages?.get(drawing.id)?.pad ?? 0) : 0;
    if (pos.x + w + cullPad < 0 || pos.x - cullPad > colLayout.total || pos.y + h + cullPad < 0 || pos.y - cullPad > rowLayout.total) continue;

    ctx.save();
    const rot = drawing.placement.rotation ?? 0;
    if (rot !== 0) {
      ctx.translate(pos.x + w / 2, pos.y + h / 2);
      ctx.rotate((rot * Math.PI) / 180);
      ctx.translate(-w / 2, -h / 2);
    } else {
      ctx.translate(pos.x, pos.y);
    }

    if (drawing.kind === 'picture') {
      const effectEntry = !blackAndWhite ? renderContext.drawingImages?.get(drawing.id) : undefined;
      if (effectEntry && effectEntry.img.complete && effectEntry.img.naturalWidth > 0) {
        ctx.drawImage(
          effectEntry.img,
          -effectEntry.pad,
          -effectEntry.pad,
          w + effectEntry.pad * 2,
          h + effectEntry.pad * 2,
        );
      } else {
        const img = renderContext.mediaImages?.get(drawing.mediaId);
        if (img && img.complete && img.naturalWidth > 0) {
          if (blackAndWhite) {
            ctx.save();
            ctx.filter = 'grayscale(100%)';
            ctx.drawImage(img, 0, 0, w, h);
            ctx.restore();
          } else {
            ctx.drawImage(img, 0, 0, w, h);
          }
        }
      }
    } else if (drawing.kind === 'shape') {
      const geom = buildShapeSvgPaths(drawing.preset, w, h, drawing.adjustments);
      const effectEntry = !blackAndWhite ? renderContext.drawingImages?.get(drawing.id) : undefined;
      if (effectEntry && effectEntry.img.complete && effectEntry.img.naturalWidth > 0) {
        ctx.drawImage(
          effectEntry.img,
          -effectEntry.pad,
          -effectEntry.pad,
          w + effectEntry.pad * 2,
          h + effectEntry.pad * 2,
        );
      } else {
        const prevAlpha = ctx.globalAlpha;
        if (drawing.opacity !== undefined && drawing.opacity < 1) {
          ctx.globalAlpha = prevAlpha * Math.max(0, drawing.opacity);
        }
        for (const p of geom.paths) {
          const path2d = new Path2D(p.d);
          if (!blackAndWhite && !p.noFill && drawing.fill && drawing.fill.kind !== 'none') {
            if (drawing.fill.kind === 'solid' && drawing.fill.colorRgb) {
              ctx.fillStyle = `#${drawing.fill.colorRgb}`;
              ctx.fill(path2d);
            } else if (drawing.fill.kind === 'gradient') {
              const { preset, startColor, midColor, endColor } = resolveGradientStops(
                drawing.fill.colorRgb,
                drawing.fill.gradientVariant,
              );
              const pct = (value: string | undefined, span: number, fallback: number): number => {
                if (!value) return fallback;
                const parsed = Number.parseFloat(value);
                return Number.isFinite(parsed) ? (parsed / 100) * span : fallback;
              };
              if (preset.kind === 'radial') {
                const cx = pct(preset.cx, w, w * 0.5);
                const cy = pct(preset.cy, h, h * 0.5);
                const rFactor = preset.cx === '50%' && preset.cy === '50%' ? 0.6 : 0.85;
                const grad = ctx.createRadialGradient(cx, cy, 0, cx, cy, Math.max(1, Math.max(w, h) * rFactor));
                grad.addColorStop(0, startColor);
                grad.addColorStop(0.55, midColor);
                grad.addColorStop(1, endColor);
                ctx.fillStyle = grad;
              } else {
                const grad = ctx.createLinearGradient(
                  pct(preset.x1, w, 0),
                  pct(preset.y1, h, 0),
                  pct(preset.x2, w, 0),
                  pct(preset.y2, h, h),
                );
                grad.addColorStop(0, startColor);
                grad.addColorStop(0.5, midColor);
                grad.addColorStop(1, endColor);
                ctx.fillStyle = grad;
              }
              ctx.fill(path2d);
            } else if (drawing.fill.kind === 'texture') {
              const tex = shapeTexturePresets.find(t => t.id === drawing.fill?.textureId) ?? shapeTexturePresets[0]!;
              ctx.fillStyle = tex.baseHex;
              ctx.fill(path2d);
            } else if (drawing.fill.kind === 'picture' && drawing.fill.mediaId) {
              const fillImg = renderContext.mediaImages?.get(drawing.fill.mediaId);
              if (fillImg && fillImg.complete && fillImg.naturalWidth > 0) {
                ctx.save();
                ctx.clip(path2d);
                if (blackAndWhite) ctx.filter = 'grayscale(100%)';
                ctx.drawImage(fillImg, 0, 0, w, h);
                ctx.restore();
              }
            }
          }
          if (drawing.outline?.colorRgb && !p.noStroke) {
            ctx.strokeStyle = blackAndWhite ? '#000000' : `#${drawing.outline.colorRgb}`;
            ctx.lineWidth = drawing.outline.width ?? 1.5;
            ctx.stroke(path2d);
          }
        }
        ctx.globalAlpha = prevAlpha;
      }
      if (drawing.text || drawing.textRuns?.length) {
        const shapeHasEmoji = blackAndWhite && (
          hasColorEmoji(drawing.text) ||
          (drawing.textRuns?.some(r => hasColorEmoji(r.text)) ?? false)
        );
        if (shapeHasEmoji) {
          ctx.save();
          ctx.filter = 'grayscale(100%)';
        }
        drawShapeTextRuns(
          ctx,
          drawing.text ?? '',
          drawing.textStyle,
          drawing.textRuns,
          w,
          h,
          fontFamily,
          blackAndWhite,
          geom.textInsets,
        );
        if (shapeHasEmoji) {
          ctx.restore();
        }
      }
    } else if (drawing.kind === 'connector') {
      const d = buildConnectorSvgPath(
        drawing.routing,
        drawing.startPoint.x * w,
        drawing.startPoint.y * h,
        drawing.endPoint.x * w,
        drawing.endPoint.y * h,
      );
      ctx.strokeStyle = blackAndWhite ? '#000000' : (drawing.outline?.colorRgb ? `#${drawing.outline.colorRgb}` : '#000000');
      ctx.lineWidth = drawing.outline?.width ?? 1.5;
      ctx.stroke(new Path2D(d));
    }
    ctx.restore();
  }

  // Native Charts
  const sheetCharts = (renderContext.workbook.charts ?? []).filter(c => c.placement.sheetId === sheet.id);
  for (const chart of sheetCharts) {
    const pos = anchorPointToContent(
      {
        row: chart.placement.row,
        column: chart.placement.column,
        offsetX: chart.placement.offsetX,
        offsetY: chart.placement.offsetY,
      },
      rowAbsOffset,
      colAbsOffset,
      originRowPx,
      originColPx,
    );
    const w = chart.placement.width;
    const h = chart.placement.height;
    if (pos.x + w < 0 || pos.x > colLayout.total || pos.y + h < 0 || pos.y > rowLayout.total) continue;
    const img = renderContext.chartImages?.get(chart.id);
    if (img && img.complete && img.naturalWidth > 0) {
      if (blackAndWhite) {
        ctx.save();
        ctx.filter = 'grayscale(100%)';
        ctx.drawImage(img, pos.x, pos.y, w, h);
        ctx.restore();
      } else {
        ctx.drawImage(img, pos.x, pos.y, w, h);
      }
    } else {
      ctx.save();
      ctx.fillStyle = '#fafafa';
      ctx.strokeStyle = '#999999';
      ctx.lineWidth = 1;
      ctx.fillRect(pos.x, pos.y, w, h);
      ctx.strokeRect(pos.x, pos.y, w, h);
      ctx.fillStyle = '#000000';
      ctx.font = `12px ${fontFamily}`;
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(chart.elements.title?.text || chart.name, pos.x + w / 2, pos.y + h / 2);
      ctx.restore();
    }
  }

  // Freehand Ink Annotations
  const inkStrokes = renderContext.hideInk
    ? []
    : [...(sheet.inkStrokes ?? [])]
      .filter(s => !s.hidden)
      .sort((a, b) => (a.zIndex ?? 0) - (b.zIndex ?? 0));
  for (const stroke of inkStrokes) {
    if (stroke.points.length === 0) continue;
    const localPts = stroke.points.map(p => ({ x: p.x - originColPx, y: p.y - originRowPx }));
    ctx.save();
    ctx.globalAlpha = Math.max(0, Math.min(1, stroke.opacity ?? 1));
    const strokeColor = stroke.colorRgb.startsWith('#') ? stroke.colorRgb : `#${stroke.colorRgb}`;
    if (stroke.tool === 'highlighter') {
      const pathStr = buildChiselHighlighterPath(localPts, stroke.width);
      if (pathStr) {
        ctx.fillStyle = blackAndWhite ? '#000000' : strokeColor;
        ctx.fill(new Path2D(pathStr));
      }
    } else {
      ctx.beginPath();
      ctx.moveTo(localPts[0]!.x, localPts[0]!.y);
      if (localPts.length === 1) {
        ctx.lineTo(localPts[0]!.x, localPts[0]!.y);
      } else {
        for (let i = 1; i < localPts.length - 1; i++) {
          const curr = localPts[i]!;
          const next = localPts[i + 1]!;
          ctx.quadraticCurveTo(curr.x, curr.y, (curr.x + next.x) / 2, (curr.y + next.y) / 2);
        }
        const last = localPts[localPts.length - 1]!;
        ctx.lineTo(last.x, last.y);
      }
      ctx.strokeStyle = blackAndWhite ? '#000000' : strokeColor;
      ctx.lineWidth = stroke.width;
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      ctx.stroke();
    }
    ctx.restore();
  }

  ctx.restore(); // floating clip
  }

  // Optional Comments / Notes printing (As displayed on sheet; At end of sheet uses separate appendix pages)
  if (printComments === 'asDisplayed' && sheet.comments?.length) {
    const rowAbsOffset = createAbsoluteOffsetFn(sheet, 'row');
    const colAbsOffset = createAbsoluteOffsetFn(sheet, 'col');
    const originRowPx = rowAbsOffset(pageSpec.extent.row);
    const originColPx = colAbsOffset(pageSpec.extent.column);
    const maxContentW = Math.max(colLayout.total, contentBoxW / scale - headingW);
    const maxContentH = Math.max(rowLayout.total, contentBoxH / scale - headingH);

    ctx.save();
    ctx.beginPath();
    ctx.rect(0, 0, maxContentW, maxContentH);
    ctx.clip();

    for (const comment of sheet.comments) {
      if (!renderContext.showAllComments && comment.visible !== true) continue;
      const merge = mergeAt(sheet, comment.row, comment.column);
      const anchorRightCol = merge ? merge.column + merge.columns - 1 : comment.column;
      const anchorRightX = colAbsOffset(anchorRightCol) + colSize(anchorRightCol) - originColPx;
      const anchorTopY = rowAbsOffset(comment.row) - originRowPx;

      const bx = anchorRightX + (comment.offsetX ?? commentDefaults.offsetX);
      const by = anchorTopY + (comment.offsetY ?? commentDefaults.offsetY);
      const bw = comment.width ?? commentDefaults.width;
      const bh = comment.height ?? commentDefaults.height;

      if (bx + bw < 0 || bx > maxContentW || by + bh < 0 || by > maxContentH) continue;

      // Connector line + small arrowhead toward anchor cell's top-right corner
      const connStartX = bx + bw < anchorRightX ? bx + bw : bx;
      const connStartY = by + bh < anchorTopY ? by + bh : by;
      ctx.save();
      ctx.strokeStyle = '#000000';
      ctx.fillStyle = '#000000';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(connStartX, connStartY);
      ctx.lineTo(anchorRightX, anchorTopY);
      ctx.stroke();

      const dx = anchorRightX - connStartX;
      const dy = anchorTopY - connStartY;
      const len = Math.hypot(dx, dy);
      if (len > 4) {
        const ux = dx / len;
        const uy = dy / len;
        const headLen = 5;
        const headW = 2.5;
        ctx.beginPath();
        ctx.moveTo(anchorRightX, anchorTopY);
        ctx.lineTo(anchorRightX - ux * headLen - uy * headW, anchorTopY - uy * headLen + ux * headW);
        ctx.lineTo(anchorRightX - ux * headLen + uy * headW, anchorTopY - uy * headLen - ux * headW);
        ctx.closePath();
        ctx.fill();
      }

      // Comment box
      ctx.fillStyle = blackAndWhite ? '#ffffff' : '#ffffe1';
      ctx.strokeStyle = '#000000';
      ctx.lineWidth = 1;
      ctx.fillRect(bx, by, bw, bh);
      ctx.strokeRect(bx, by, bw, bh);

      // Clipped wrapped author + body text
      ctx.beginPath();
      ctx.rect(bx + 3, by + 3, Math.max(0, bw - 6), Math.max(0, bh - 6));
      ctx.clip();
      ctx.fillStyle = '#000000';
      if (blackAndWhite && (hasColorEmoji(comment.author) || hasColorEmoji(comment.text))) {
        ctx.filter = 'grayscale(100%)';
      }
      ctx.textAlign = 'left';
      ctx.textBaseline = 'top';
      const lineHeight = 13;
      const maxTextW = Math.max(12, bw - 10);
      let ty = by + 4;
      if (comment.author) {
        ctx.font = `700 10px ${fontFamily}`;
        ctx.fillText(`${comment.author}:`, bx + 5, ty, maxTextW);
        ty += lineHeight;
      }
      if (comment.text) {
        ctx.font = `10px ${fontFamily}`;
        const paragraphs = comment.text.split('\n');
        for (const para of paragraphs) {
          if (ty > by + bh) break;
          if (!para) {
            ty += lineHeight;
            continue;
          }
          const words = para.split(/\s+/);
          let line = '';
          for (const word of words) {
            const candidate = line ? `${line} ${word}` : word;
            if (line && ctx.measureText(candidate).width > maxTextW) {
              ctx.fillText(line, bx + 5, ty);
              ty += lineHeight;
              line = word;
              if (ty > by + bh) break;
            } else {
              line = candidate;
            }
          }
          if (line && ty <= by + bh) {
            ctx.fillText(line, bx + 5, ty);
            ty += lineHeight;
          }
        }
      }
      ctx.restore();
    }
    ctx.restore();
  }

  ctx.restore(); // heading translate
  ctx.restore(); // margin clip

  // Optional Show Margins preview guides
  drawMarginGuides();
}

/**
 * Renders one PrintJobPage to an offscreen PNG data URL for browser printing / PDF export.
 */
export function renderPrintPageToDataUrl(
  page: PrintJobPage,
  renderContext: PrintRenderContext,
  dpr = 2,
): string {
  const offscreen = document.createElement('canvas');
  renderPrintPageToCanvas(offscreen, page, renderContext, dpr);
  return offscreen.toDataURL('image/png');
}
