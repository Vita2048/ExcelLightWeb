import type { Element } from '@xmldom/xmldom';
import {
  bevelPresetToOoxml,
  decodeBase64Bytes,
  encodeBase64Bytes,
  extensionForMime,
  inspectMediaBytes,
  isValidDrawing3dLightDirection,
  isValidDrawingLineDash,
  lightRigToOoxml,
  materialToOoxml,
  mediaLimits,
  mimeForExtension,
  normalizeDrawing3dEffects,
  ooxmlToBevelPreset,
  ooxmlToLightRig,
  ooxmlToMaterial,
  type ConnectorObject,
  type Drawing3dBevel,
  type Drawing3dBevelPreset,
  type Drawing3dEffects,
  type Drawing3dLightDirection,
  type Drawing3dLightRig,
  type Drawing3dMaterial,
  type DrawingBorderStyle,
  type DrawingFillStyle,
  type DrawingHyperlink,
  type DrawingLineDash,
  type DrawingObject,
  type DrawingPlacement,
  type DrawingPlacementMode,
  type DrawingTextHorizontalAlign,
  type DrawingTextRun,
  type DrawingTextStyle,
  type DrawingTextVerticalAlign,
  type MediaAsset,
  type MediaMimeType,
  type PictureCrop,
  type PictureEffects,
  type PictureGlowEffect,
  type PictureObject,
  type ShapeCustomSubpath,
  type ShapeCustomVertex,
  type ShapeObject,
} from '../../core/drawing';
import { isFontFamily } from '../../core/formats/appearance';
import { hyperlinkLimits, isValidHyperlinkTarget } from '../../core/hyperlink';
import { inkLimits, inkStrokeBounds, type InkStroke } from '../../core/ink';
import type { SlicerDocument } from '../../core/slicer';
import type { TimelineDocument } from '../../core/timeline';
import { buildSlicerGraphicFrameInnerXml } from './xlsx-slicers';
import { buildTimelineGraphicFrameInnerXml } from './xlsx-timelines';
import {
  buildInkContentPartXml,
  buildInkMlXml,
  customXmlRelType,
  parseInkMlPart,
} from './xlsx-ink';
import {
  isValidConnectorArrowHead,
  isValidShapePreset,
  normalizeConnectorEndpoints,
  type ConnectorArrowHead,
  type ConnectorRouting,
  type ShapePreset,
} from '../../core/shape-geometry';
import { getEcmaPresetAdjustmentNames } from '../../core/ecma376-geometry';
import { normalizeTextRuns, resolvedTextRuns } from '../../core/shape-text-runs';
import { documentLimits, type AxisDimension, type DocumentId, type IdFactory, type SheetDocument, type WorkbookDocument } from '../../core/workbook';
import { ordinalNameKey } from '../../core/workbook-validation';
import {
  buildChartExXml,
  buildChartXml,
  chartExRelType,
  chartRelType,
  isChartExType,
  isExportableOoxmlChart,
  type ChartSheetMeta,
} from './xlsx-charts';
import { applyOoxmlTint, defaultOfficeThemeColors } from './xlsx-colors';
import { hyperlinkRelType } from './xlsx-hyperlinks';
import {
  attr,
  childElements,
  descendantElements,
  escapeAttribute,
  escapeText,
  firstChild,
  isTruthyAttribute,
  parseXmlPart,
  relationshipNamespace,
  textOf,
} from './xlsx-xml';

export const drawingRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
export const drawingContentType = 'application/vnd.openxmlformats-officedocument.drawing+xml';
export const imageRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

const xdrNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const aNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const packageRelationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';

const emuPerPx = 9525;
const emuPerPt = 12700;
const angleUnitPerDeg = 60_000;
const defaultColWidthPx = 96;
const defaultRowHeightPx = 26;

const presetColorHex: Readonly<Record<string, string>> = {
  black: '000000',
  white: 'FFFFFF',
  red: 'FF0000',
  green: '008000',
  blue: '0000FF',
  yellow: 'FFFF00',
  cyan: '00FFFF',
  aqua: '00FFFF',
  magenta: 'FF00FF',
  fuchsia: 'FF00FF',
  gray: '808080',
  grey: '808080',
  dkgray: '404040',
  darkgrey: '404040',
  darkgray: '404040',
  ltgray: 'D3D3D3',
  lightgrey: 'D3D3D3',
  lightgray: 'D3D3D3',
  silver: 'C0C0C0',
  orange: 'FFA500',
  purple: '800080',
  pink: 'FFC0CB',
  brown: 'A52A2A',
  navy: '000080',
  teal: '008080',
  olive: '808000',
  maroon: '800000',
  lime: '00FF00',
  gold: 'FFD700',
  royalblue: '4169E1',
  cornflowerblue: '6495ED',
  steelblue: '4682B4',
  skyblue: '87CEEB',
  darkblue: '00008B',
  darkgreen: '006400',
  darkred: '8B0000',
  transparent: '000000',
};

const schemeSlotIndex: Readonly<Record<string, number>> = {
  bg1: 0,
  lt1: 0,
  tx1: 1,
  dk1: 1,
  bg2: 2,
  lt2: 2,
  tx2: 3,
  dk2: 3,
  accent1: 4,
  accent2: 5,
  accent3: 6,
  accent4: 7,
  accent5: 8,
  accent6: 9,
  hlink: 10,
  folhlink: 11,
};

interface DrawingRel {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly external: boolean;
}

interface SheetAxisModel {
  readonly defaultRowHeight: number;
  readonly defaultColWidth: number;
  readonly rows: readonly AxisDimension[];
  readonly columns: readonly AxisDimension[];
}

interface PixelRect {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

interface EmuBox {
  readonly x: number;
  readonly y: number;
  readonly cx: number;
  readonly cy: number;
  readonly rotation: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
}

interface ResolvedColor {
  readonly rgb: string;
  readonly alpha?: number;
}

export interface ImportedDrawingGraphicFrame {
  readonly sheetId: DocumentId;
  readonly kind: 'slicer' | 'timeline';
  readonly name: string;
  readonly anchor: {
    readonly row: number;
    readonly column: number;
    readonly offsetX: number;
    readonly offsetY: number;
    readonly width: number;
    readonly height: number;
  };
  readonly zIndex: number;
  readonly groupId?: DocumentId;
}

export interface ImportDrawingsResult {
  readonly document: WorkbookDocument;
  readonly importedDrawingParts: ReadonlySet<string>;
  readonly importedMediaParts: ReadonlySet<string>;
  readonly hasUnsupportedDrawings: boolean;
  readonly graphicFrames: readonly ImportedDrawingGraphicFrame[];
}

export interface ExportedDrawingSheetPart {
  readonly sheetIndex: number;
  readonly drawingNumber: number;
  readonly drawingPath: string;
  readonly relsPath?: string;
  readonly xml: string;
  readonly relsXml?: string;
}

export interface ExportedMediaPart {
  readonly path: string;
  readonly extension: string;
  readonly mimeType: MediaMimeType;
  readonly bytes: Uint8Array;
}

export interface ExportedInkPart {
  readonly path: string;
  readonly xml: string;
}

export interface ExportedChartPart {
  readonly path: string;
  readonly xml: string;
  readonly isChartEx?: boolean;
}

export interface WorkbookDrawingsExport {
  readonly sheetDrawings: readonly ExportedDrawingSheetPart[];
  readonly mediaParts: readonly ExportedMediaPart[];
  readonly mediaExtensions: readonly { readonly extension: string; readonly mimeType: MediaMimeType }[];
  readonly inkParts: readonly ExportedInkPart[];
  readonly chartParts: readonly ExportedChartPart[];
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value));
}

function roundPx(value: number): number {
  return Math.round(value * 100) / 100;
}

function relsPathFor(partPath: string): string {
  const slash = partPath.lastIndexOf('/');
  const dir = slash >= 0 ? partPath.slice(0, slash) : '';
  const file = slash >= 0 ? partPath.slice(slash + 1) : partPath;
  return `${dir ? `${dir}/` : ''}_rels/${file}.rels`;
}

function resolveRelativeTarget(basePartPath: string, target: string): string | undefined {
  const text = target.replaceAll('\\', '/').trim();
  if (!text || text.includes(':')) return undefined;
  const segments = text.startsWith('/') ? [] : basePartPath.split('/').slice(0, -1);
  for (const part of text.replace(/^\/+/u, '').split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') {
      if (segments.length === 0) return undefined;
      segments.pop();
      continue;
    }
    segments.push(part);
  }
  return segments.join('/');
}

function readDrawingRels(parts: ReadonlyMap<string, Uint8Array>, partPath: string): readonly DrawingRel[] {
  const bytes = parts.get(relsPathFor(partPath).toLowerCase());
  if (!bytes) return [];
  const doc = parseXmlPart(bytes, `Relationships for ${partPath}`);
  const rels: DrawingRel[] = [];
  for (const rel of childElements(doc.root, 'Relationship')) {
    const id = attr(rel, 'Id');
    const type = attr(rel, 'Type') ?? '';
    const rawTarget = attr(rel, 'Target');
    if (!id || !rawTarget) continue;
    const isExternal = attr(rel, 'TargetMode') === 'External';
    if (isExternal) {
      rels.push({ id, type, target: rawTarget, external: true });
      continue;
    }
    const target = resolveRelativeTarget(partPath, rawTarget);
    if (target) rels.push({ id, type, target, external: false });
  }
  return rels;
}

function relIdAttr(el: Element | undefined, localName: string): string | undefined {
  if (!el) return undefined;
  const qualified = el.getAttributeNS(relationshipNamespace, localName);
  return qualified === null || qualified === '' ? attr(el, `r:${localName}`) : qualified;
}

function buildSheetAxisModel(sheet: SheetDocument): SheetAxisModel {
  return {
    defaultRowHeight: sheet.defaultRowHeight ?? defaultRowHeightPx,
    defaultColWidth: sheet.defaultColumnWidth ?? defaultColWidthPx,
    rows: [...sheet.rows].sort((a, b) => a.index - b.index),
    columns: [...sheet.columns].sort((a, b) => a.index - b.index),
  };
}

function axisStartPx(dimensions: readonly AxisDimension[], defaultSize: number, index1Based: number): number {
  const clampedIndex = Math.max(1, index1Based);
  let pos = (clampedIndex - 1) * defaultSize;
  for (const dim of dimensions) {
    if (dim.index >= clampedIndex) break;
    const size = dim.hidden ? 0 : (dim.size ?? defaultSize);
    pos += size - defaultSize;
  }
  return pos;
}

function axisTrackSize(dimensions: readonly AxisDimension[], defaultSize: number, index1Based: number): number {
  const clampedIndex = Math.max(1, index1Based);
  for (const dim of dimensions) {
    if (dim.index === clampedIndex) return dim.hidden ? 0 : (dim.size ?? defaultSize);
    if (dim.index > clampedIndex) break;
  }
  return defaultSize;
}

function axisTrackAtPx(
  dimensions: readonly AxisDimension[],
  defaultSize: number,
  maxIndex: number,
  targetPx: number,
): { readonly index: number; readonly offset: number } {
  const px = Math.max(0, targetPx);
  let cursorIndex = 1;
  let cursorPx = 0;
  for (const dim of dimensions) {
    if (dim.index > maxIndex) break;
    if (dim.index > cursorIndex) {
      const gapCount = dim.index - cursorIndex;
      const gapPx = gapCount * defaultSize;
      if (px < cursorPx + gapPx) {
        const offsetCount = Math.floor((px - cursorPx) / defaultSize);
        const index = cursorIndex + offsetCount;
        return {
          index,
          offset: px - (cursorPx + offsetCount * defaultSize),
        };
      }
      cursorPx += gapPx;
      cursorIndex = dim.index;
    }
    const size = dim.hidden ? 0 : (dim.size ?? defaultSize);
    if (px < cursorPx + size) {
      return {
        index: dim.index,
        offset: px - cursorPx,
      };
    }
    cursorPx += size;
    cursorIndex = dim.index + 1;
  }
  const offsetCount = Math.floor(Math.max(0, px - cursorPx) / defaultSize);
  const index = Math.min(maxIndex, cursorIndex + offsetCount);
  const trackStart = cursorPx + (index - cursorIndex) * defaultSize;
  return {
    index,
    offset: px - trackStart,
  };
}

function placementToPixelRect(placement: DrawingPlacement, axis: SheetAxisModel): PixelRect {
  const x = axisStartPx(axis.columns, axis.defaultColWidth, placement.column) + placement.offsetX;
  const y = axisStartPx(axis.rows, axis.defaultRowHeight, placement.row) + placement.offsetY;
  return {
    x: Math.max(0, x),
    y: Math.max(0, y),
    width: clamp(placement.width, 1, 4096),
    height: clamp(placement.height, 1, 4096),
  };
}

function pixelRectToPlacement(
  rect: PixelRect,
  sheetId: DocumentId,
  axis: SheetAxisModel,
  mode: DrawingPlacementMode,
  rotation?: number,
  flipH?: boolean,
  flipV?: boolean,
  zIndex?: number,
): DrawingPlacement {
  const width = clamp(roundPx(rect.width), 16, 4096);
  const height = clamp(roundPx(rect.height), 16, 4096);
  const colPos = axisTrackAtPx(axis.columns, axis.defaultColWidth, documentLimits.columns, rect.x);
  const rowPos = axisTrackAtPx(axis.rows, axis.defaultRowHeight, documentLimits.rows, rect.y);
  const offsetX = clamp(roundPx(rect.x < 0 ? rect.x : colPos.offset), -4096, 4096);
  const offsetY = clamp(roundPx(rect.y < 0 ? rect.y : rowPos.offset), -4096, 4096);
  const normalizedRot = rotation !== undefined && Number.isFinite(rotation)
    ? Math.round((((rotation % 360) + 360) % 360) * 100) / 100
    : 0;
  return {
    sheetId,
    row: rowPos.index,
    column: colPos.index,
    offsetX,
    offsetY,
    width,
    height,
    mode,
    ...(zIndex !== undefined && { zIndex }),
    ...(normalizedRot !== 0 && { rotation: normalizedRot }),
    ...(flipH && { flipH: true }),
    ...(flipV && { flipV: true }),
  };
}

function parseRgb6(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const match = /^#?([0-9a-fA-F]{6})$/u.exec(raw.trim());
  return match?.[1]?.toUpperCase();
}

function applyLuminanceModOffset(hex: string, lumMod: number, lumOff: number): string {
  const r = Number.parseInt(hex.slice(0, 2), 16) / 255;
  const g = Number.parseInt(hex.slice(2, 4), 16) / 255;
  const b = Number.parseInt(hex.slice(4, 6), 16) / 255;

  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;

  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
    else if (max === g) h = (b - r) / d + 2;
    else h = (r - g) / d + 4;
    h /= 6;
  }

  l = clamp(l * lumMod + lumOff, 0, 1);

  const hue2rgb = (p: number, q: number, tIn: number) => {
    let t = tIn;
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };

  let nr: number;
  let ng: number;
  let nb: number;
  if (s === 0) {
    nr = l;
    ng = l;
    nb = l;
  } else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    nr = hue2rgb(p, q, h + 1 / 3);
    ng = hue2rgb(p, q, h);
    nb = hue2rgb(p, q, h - 1 / 3);
  }
  const toHex = (v: number) => Math.round(v * 255).toString(16).toUpperCase().padStart(2, '0');
  return `${toHex(nr)}${toHex(ng)}${toHex(nb)}`;
}

function resolveColorElement(
  container: Element | undefined,
  themeColors: readonly string[],
  phClr?: string,
): ResolvedColor | undefined {
  if (!container) return undefined;
  let colorNode: Element | undefined;
  let baseHex: string | undefined;

  const srgb = firstChild(container, 'srgbClr');
  if (srgb) {
    colorNode = srgb;
    baseHex = parseRgb6(attr(srgb, 'val'));
  }
  if (!baseHex) {
    const scheme = firstChild(container, 'schemeClr');
    if (scheme) {
      colorNode = scheme;
      const key = (attr(scheme, 'val') ?? '').trim().toLowerCase();
      if (key === 'phclr') {
        baseHex = phClr;
      } else {
        const idx = schemeSlotIndex[key];
        if (idx !== undefined && idx < themeColors.length) {
          baseHex = themeColors[idx];
        }
      }
    }
  }
  if (!baseHex) {
    const sys = firstChild(container, 'sysClr');
    if (sys) {
      colorNode = sys;
      baseHex = parseRgb6(attr(sys, 'lastClr'));
      if (!baseHex) {
        const sysVal = (attr(sys, 'val') ?? '').toLowerCase();
        baseHex = sysVal === 'window' ? 'FFFFFF' : '000000';
      }
    }
  }
  if (!baseHex) {
    const prst = firstChild(container, 'prstClr');
    if (prst) {
      colorNode = prst;
      const key = (attr(prst, 'val') ?? '').trim().toLowerCase();
      baseHex = presetColorHex[key];
    }
  }
  if (!baseHex || !colorNode) return undefined;

  let hex = baseHex;
  const tintEl = firstChild(colorNode, 'tint');
  if (tintEl) {
    const raw = Number(attr(tintEl, 'val'));
    if (Number.isFinite(raw)) {
      const amount = 1 - clamp(raw / 100_000, 0, 1);
      if (amount > 0) hex = applyOoxmlTint(hex, amount);
    }
  }
  const shadeEl = firstChild(colorNode, 'shade');
  if (shadeEl) {
    const raw = Number(attr(shadeEl, 'val'));
    if (Number.isFinite(raw)) {
      const amount = clamp(raw / 100_000, 0, 1) - 1;
      if (amount < 0) hex = applyOoxmlTint(hex, amount);
    }
  }
  const lumModEl = firstChild(colorNode, 'lumMod');
  const lumOffEl = firstChild(colorNode, 'lumOff');
  if (lumModEl || lumOffEl) {
    const lumModRaw = lumModEl ? Number(attr(lumModEl, 'val')) : 100_000;
    const lumOffRaw = lumOffEl ? Number(attr(lumOffEl, 'val')) : 0;
    const lumMod = Number.isFinite(lumModRaw) ? lumModRaw / 100_000 : 1;
    const lumOff = Number.isFinite(lumOffRaw) ? lumOffRaw / 100_000 : 0;
    if (Math.abs(lumMod - 1) > 1e-6 || Math.abs(lumOff) > 1e-6) {
      hex = applyLuminanceModOffset(hex, lumMod, lumOff);
    }
  }

  const alphaEl = firstChild(colorNode, 'alpha');
  let alpha: number | undefined;
  if (alphaEl) {
    const raw = Number(attr(alphaEl, 'val'));
    if (Number.isFinite(raw)) alpha = clamp(raw / 100_000, 0, 1);
  }
  return {
    rgb: hex,
    ...(alpha !== undefined && { alpha }),
  };
}

function readAnchorMarkerPx(
  marker: Element | undefined,
  axis: SheetAxisModel,
): { readonly x: number; readonly y: number } {
  const colRaw = Number(textOf(firstChild(marker, 'col')) ?? '0');
  const rowRaw = Number(textOf(firstChild(marker, 'row')) ?? '0');
  const colOffRaw = Number(textOf(firstChild(marker, 'colOff')) ?? '0');
  const rowOffRaw = Number(textOf(firstChild(marker, 'rowOff')) ?? '0');
  const col1 = Number.isFinite(colRaw) ? clamp(Math.round(colRaw) + 1, 1, documentLimits.columns) : 1;
  const row1 = Number.isFinite(rowRaw) ? clamp(Math.round(rowRaw) + 1, 1, documentLimits.rows) : 1;
  const colWidth = axisTrackSize(axis.columns, axis.defaultColWidth, col1);
  const rowHeight = axisTrackSize(axis.rows, axis.defaultRowHeight, row1);
  const offsetX = clamp(Number.isFinite(colOffRaw) ? colOffRaw / emuPerPx : 0, 0, colWidth);
  const offsetY = clamp(Number.isFinite(rowOffRaw) ? rowOffRaw / emuPerPx : 0, 0, rowHeight);
  return {
    x: axisStartPx(axis.columns, axis.defaultColWidth, col1) + offsetX,
    y: axisStartPx(axis.rows, axis.defaultRowHeight, row1) + offsetY,
  };
}

function readXfrm(el: Element | undefined): EmuBox | undefined {
  if (!el) return undefined;
  const offEl = firstChild(el, 'off');
  const extEl = firstChild(el, 'ext');
  const x = offEl ? Number(attr(offEl, 'x') ?? '0') : 0;
  const y = offEl ? Number(attr(offEl, 'y') ?? '0') : 0;
  const cx = extEl ? Number(attr(extEl, 'cx') ?? '0') : 0;
  const cy = extEl ? Number(attr(extEl, 'cy') ?? '0') : 0;
  const rotRaw = Number(attr(el, 'rot') ?? '0');
  return {
    x: Number.isFinite(x) ? x : 0,
    y: Number.isFinite(y) ? y : 0,
    cx: Number.isFinite(cx) ? cx : 0,
    cy: Number.isFinite(cy) ? cy : 0,
    rotation: Number.isFinite(rotRaw) ? rotRaw / angleUnitPerDeg : 0,
    flipH: isTruthyAttribute(el, 'flipH'),
    flipV: isTruthyAttribute(el, 'flipV'),
  };
}

function readAnchorBoundsPx(
  anchorEl: Element,
  axis: SheetAxisModel,
): { readonly mode: DrawingPlacementMode; readonly rect: PixelRect; readonly rawEndX: number; readonly rawEndY: number } | undefined {
  const tag = anchorEl.localName;
  const editAs = attr(anchorEl, 'editAs');
  if (tag === 'twoCellAnchor') {
    const fromEl = firstChild(anchorEl, 'from');
    const toEl = firstChild(anchorEl, 'to');
    if (!fromEl || !toEl) return undefined;
    const from = readAnchorMarkerPx(fromEl, axis);
    const to = readAnchorMarkerPx(toEl, axis);
    const mode: DrawingPlacementMode = editAs === 'absolute'
      ? 'freeFloating'
      : editAs === 'oneCell'
        ? 'moveOnly'
        : 'moveAndSize';
    return {
      mode,
      rect: {
        x: Math.min(from.x, to.x),
        y: Math.min(from.y, to.y),
        width: Math.abs(to.x - from.x),
        height: Math.abs(to.y - from.y),
      },
      rawEndX: to.x,
      rawEndY: to.y,
    };
  }
  if (tag === 'oneCellAnchor') {
    const fromEl = firstChild(anchorEl, 'from');
    const extEl = firstChild(anchorEl, 'ext');
    if (!fromEl || !extEl) return undefined;
    const from = readAnchorMarkerPx(fromEl, axis);
    const cx = Number(attr(extEl, 'cx') ?? '');
    const cy = Number(attr(extEl, 'cy') ?? '');
    if (!Number.isFinite(cx) || !Number.isFinite(cy)) return undefined;
    const width = Math.max(0, cx / emuPerPx);
    const height = Math.max(0, cy / emuPerPx);
    return {
      mode: editAs === 'absolute' ? 'freeFloating' : 'moveOnly',
      rect: { x: from.x, y: from.y, width, height },
      rawEndX: from.x + width,
      rawEndY: from.y + height,
    };
  }
  if (tag === 'absoluteAnchor') {
    const posEl = firstChild(anchorEl, 'pos');
    const extEl = firstChild(anchorEl, 'ext');
    if (!posEl || !extEl) return undefined;
    const xRaw = Number(attr(posEl, 'x') ?? '');
    const yRaw = Number(attr(posEl, 'y') ?? '');
    const cx = Number(attr(extEl, 'cx') ?? '');
    const cy = Number(attr(extEl, 'cy') ?? '');
    if (!Number.isFinite(xRaw) || !Number.isFinite(yRaw) || !Number.isFinite(cx) || !Number.isFinite(cy)) {
      return undefined;
    }
    const x = xRaw / emuPerPx;
    const y = yRaw / emuPerPx;
    const width = Math.max(0, cx / emuPerPx);
    const height = Math.max(0, cy / emuPerPx);
    return {
      mode: 'freeFloating',
      rect: { x, y, width, height },
      rawEndX: x + width,
      rawEndY: y + height,
    };
  }
  return undefined;
}

function readHyperlinkFromCNvPr(
  cNvPr: Element | undefined,
  relMap: ReadonlyMap<string, DrawingRel>,
): DrawingHyperlink | undefined {
  const hlink = firstChild(cNvPr, 'hlinkClick');
  if (!hlink) return undefined;
  const rid = relIdAttr(hlink, 'id');
  const tooltip = attr(hlink, 'tooltip')?.trim();
  const safeTooltip = tooltip
    ? tooltip.slice(0, hyperlinkLimits.tooltipLength).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/gu, '')
    : undefined;
  if (rid) {
    const rel = relMap.get(rid);
    if (rel) {
      if (rel.external && isValidHyperlinkTarget(rel.target)) {
        return {
          target: rel.target,
          ...(safeTooltip && { tooltip: safeTooltip }),
        };
      }
      if (!rel.external && rel.target.startsWith('#')) {
        const location = rel.target.slice(1).trim().slice(0, hyperlinkLimits.locationLength);
        if (location) {
          return {
            location,
            ...(safeTooltip && { tooltip: safeTooltip }),
          };
        }
      }
    }
  }
  const action = attr(hlink, 'action')?.trim();
  if (action && action.startsWith('ppaction://')) return undefined;
  return undefined;
}

function mapOoxmlDash(val: string | undefined): DrawingLineDash | undefined {
  switch (val) {
    case 'solid': return 'solid';
    case 'dot': return 'roundDot';
    case 'sysDot': return 'squareDot';
    case 'dash':
    case 'sysDash': return 'dash';
    case 'dashDot':
    case 'sysDashDot': return 'dashDot';
    case 'lgDash': return 'longDash';
    case 'lgDashDot': return 'longDashDot';
    case 'lgDashDotDot':
    case 'sysDashDotDot': return 'longDashDotDot';
    default:
      return val && isValidDrawingLineDash(val) ? val : undefined;
  }
}

function toOoxmlDash(dash: DrawingLineDash | undefined): string | undefined {
  switch (dash) {
    case 'solid': return 'solid';
    case 'roundDot': return 'dot';
    case 'squareDot': return 'sysDot';
    case 'dash': return 'dash';
    case 'dashDot': return 'dashDot';
    case 'longDash': return 'lgDash';
    case 'longDashDot': return 'lgDashDot';
    case 'longDashDotDot': return 'lgDashDotDot';
    default: return undefined;
  }
}

function mapOoxmlArrow(val: string | undefined): ConnectorArrowHead | undefined {
  switch (val) {
    case 'none': return 'none';
    case 'triangle': return 'triangle';
    case 'stealth': return 'stealth';
    case 'diamond': return 'diamond';
    case 'oval': return 'oval';
    case 'arrow':
    case 'open': return 'open';
    default:
      return val && isValidConnectorArrowHead(val) ? val : undefined;
  }
}

function toOoxmlArrow(arrow: ConnectorArrowHead | undefined): string | undefined {
  if (!arrow || arrow === 'none') return undefined;
  if (arrow === 'open') return 'arrow';
  return arrow;
}

function readLineStyle(
  lnEl: Element | undefined,
  themeColors: readonly string[],
  fallbackColorHex?: string,
): { readonly border?: DrawingBorderStyle; readonly isNoFill?: boolean; readonly alpha?: number } {
  if (!lnEl) {
    return fallbackColorHex ? { border: { colorRgb: fallbackColorHex, width: 1 } } : {};
  }
  if (firstChild(lnEl, 'noFill')) {
    return { isNoFill: true };
  }
  const solid = resolveColorElement(firstChild(lnEl, 'solidFill'), themeColors);
  const colorRgb = solid?.rgb ?? fallbackColorHex;
  const wAttr = attr(lnEl, 'w');
  const wEmu = wAttr !== undefined ? Number(wAttr) : undefined;
  const width = wEmu !== undefined && Number.isFinite(wEmu) && wEmu >= 0
    ? clamp(Math.round((wEmu / emuPerPt) * 100) / 100, 0, 24)
    : undefined;
  const dash = mapOoxmlDash(attr(firstChild(lnEl, 'prstDash'), 'val'));
  if (!colorRgb && width === undefined && !dash) return {};
  return {
    border: {
      ...(colorRgb && { colorRgb }),
      ...(width !== undefined && { width }),
      ...(dash && { dash }),
    },
    ...(solid?.alpha !== undefined && { alpha: solid.alpha }),
  };
}

function readStyleRefColor(
  styleEl: Element | undefined,
  refTag: 'fillRef' | 'lnRef' | 'fontRef',
  themeColors: readonly string[],
): string | undefined {
  const ref = firstChild(styleEl, refTag);
  if (!ref) return undefined;
  const idx = Number(attr(ref, 'idx') ?? '0');
  if (idx === 0 && refTag !== 'fontRef') return undefined;
  return resolveColorElement(ref, themeColors)?.rgb;
}

function readCustomGeom(
  custGeomEl: Element,
  defaultWidthEmu: number,
  defaultHeightEmu: number,
): readonly ShapeCustomSubpath[] | undefined {
  const pathLst = firstChild(custGeomEl, 'pathLst');
  if (!pathLst) return undefined;
  const subpaths: ShapeCustomSubpath[] = [];
  let totalVertices = 0;

  const pushPoint = (
    list: ShapeCustomVertex[],
    pt: ShapeCustomVertex,
  ): boolean => {
    if (totalVertices >= 1024) return false;
    totalVertices += 1;
    list.push(pt);
    return true;
  };

  for (const pathEl of childElements(pathLst, 'path')) {
    const wAttr = Number(attr(pathEl, 'w') ?? '');
    const hAttr = Number(attr(pathEl, 'h') ?? '');
    const pathW = Number.isFinite(wAttr) && wAttr > 0 ? wAttr : (defaultWidthEmu > 0 ? defaultWidthEmu : 100_000);
    const pathH = Number.isFinite(hAttr) && hAttr > 0 ? hAttr : (defaultHeightEmu > 0 ? defaultHeightEmu : 100_000);
    const noFill = attr(pathEl, 'fill') === 'none';
    const noStroke = attr(pathEl, 'stroke') === '0';

    let current: ShapeCustomVertex[] = [];
    let closed = false;

    const flushSubpath = () => {
      if (current.length > 0 && subpaths.length < 256) {
        subpaths.push({
          points: current,
          closed,
          ...(noFill && { noFill: true }),
          ...(noStroke && { noStroke: true }),
        });
      }
      current = [];
      closed = false;
    };

    const normPt = (ptEl: Element | undefined) => {
      const rawX = Number(attr(ptEl, 'x') ?? '0');
      const rawY = Number(attr(ptEl, 'y') ?? '0');
      const x = Number.isFinite(rawX) ? clamp(Math.round((rawX / pathW) * 10_000) / 10_000, -2, 3) : 0;
      const y = Number.isFinite(rawY) ? clamp(Math.round((rawY / pathH) * 10_000) / 10_000, -2, 3) : 0;
      return { x, y };
    };

    for (const cmd of childElements(pathEl)) {
      const name = cmd.localName;
      if (name === 'moveTo') {
        flushSubpath();
        const pt = normPt(firstChild(cmd, 'pt'));
        pushPoint(current, { x: pt.x, y: pt.y, kind: 'line' });
      } else if (name === 'lnTo') {
        const pt = normPt(firstChild(cmd, 'pt'));
        pushPoint(current, { x: pt.x, y: pt.y, kind: 'line' });
      } else if (name === 'cubicBezTo') {
        const pts = childElements(cmd, 'pt');
        if (pts.length >= 3) {
          const cp1 = normPt(pts[0]);
          const cp2 = normPt(pts[1]);
          const end = normPt(pts[2]);
          pushPoint(current, { x: end.x, y: end.y, cp1, cp2, kind: 'cubic' });
        }
      } else if (name === 'quadBezTo') {
        const pts = childElements(cmd, 'pt');
        if (pts.length >= 2) {
          const prev = current.at(-1) ?? { x: 0, y: 0 };
          const q1 = normPt(pts[0]);
          const end = normPt(pts[1]);
          const cp1 = {
            x: clamp(Math.round((prev.x + (2 / 3) * (q1.x - prev.x)) * 10_000) / 10_000, -2, 3),
            y: clamp(Math.round((prev.y + (2 / 3) * (q1.y - prev.y)) * 10_000) / 10_000, -2, 3),
          };
          const cp2 = {
            x: clamp(Math.round((end.x + (2 / 3) * (q1.x - end.x)) * 10_000) / 10_000, -2, 3),
            y: clamp(Math.round((end.y + (2 / 3) * (q1.y - end.y)) * 10_000) / 10_000, -2, 3),
          };
          pushPoint(current, { x: end.x, y: end.y, cp1, cp2, kind: 'cubic' });
        }
      } else if (name === 'close') {
        closed = true;
      }
    }
    flushSubpath();
  }

  return subpaths.length > 0 ? subpaths : undefined;
}

function readTextRunProps(
  rPr: Element | undefined,
  themeColors: readonly string[],
  defaultFontColor?: string,
): DrawingTextStyle {
  if (!rPr) return defaultFontColor ? { colorRgb: defaultFontColor } : {};
  const szRaw = attr(rPr, 'sz');
  const szNum = szRaw !== undefined ? Number(szRaw) : undefined;
  const fontSize = szNum !== undefined && Number.isFinite(szNum) && szNum > 0
    ? clamp(Math.round((szNum / 100) * 10) / 10, 6, 144)
    : undefined;
  const bold = attr(rPr, 'b') !== undefined ? isTruthyAttribute(rPr, 'b') : undefined;
  const italic = attr(rPr, 'i') !== undefined ? isTruthyAttribute(rPr, 'i') : undefined;
  const uAttr = attr(rPr, 'u');
  const underline = uAttr !== undefined ? uAttr !== 'none' : undefined;
  const latin = firstChild(rPr, 'latin');
  const typeface = attr(latin, 'typeface')?.trim();
  const fontFamily = typeface && !typeface.startsWith('+') && isFontFamily(typeface) ? typeface : undefined;
  const solid = resolveColorElement(firstChild(rPr, 'solidFill'), themeColors);
  const colorRgb = solid?.rgb ?? defaultFontColor;
  return {
    ...(fontFamily && { fontFamily }),
    ...(fontSize !== undefined && { fontSize }),
    ...(bold !== undefined && { bold }),
    ...(italic !== undefined && { italic }),
    ...(underline !== undefined && { underline }),
    ...(colorRgb && { colorRgb }),
  };
}

function readShapeTxBody(
  txBody: Element | undefined,
  themeColors: readonly string[],
  defaultFontColor?: string,
): {
  readonly text?: string;
  readonly textStyle?: DrawingTextStyle;
  readonly textRuns?: readonly DrawingTextRun[];
  readonly hasWordArt?: boolean;
} {
  if (!txBody) return {};
  const bodyPr = firstChild(txBody, 'bodyPr');
  const prstTxWarp = firstChild(bodyPr, 'prstTxWarp');
  const warpPrst = attr(prstTxWarp, 'prst');
  const mappedTransform = warpPrst ? textWarpOoxmlToId[warpPrst.toLowerCase()] : undefined;
  const hasWordArt = Boolean(prstTxWarp && warpPrst && warpPrst !== 'textNoShape' && !mappedTransform);

  const anchor = attr(bodyPr, 'anchor');
  const verticalAlign: DrawingTextVerticalAlign | undefined = anchor === 't'
    ? 'top'
    : anchor === 'ctr'
      ? 'middle'
      : anchor === 'b'
        ? 'bottom'
        : undefined;

  const parseIns = (name: string): number | undefined => {
    const raw = attr(bodyPr, name);
    if (raw === undefined) return undefined;
    const n = Number(raw);
    return Number.isFinite(n) && n >= 0 ? clamp(Math.round((n / emuPerPx) * 10) / 10, 0, 256) : undefined;
  };
  const lIns = parseIns('lIns');
  const rIns = parseIns('rIns');
  const tIns = parseIns('tIns');
  const bIns = parseIns('bIns');
  const padding = lIns !== undefined || rIns !== undefined || tIns !== undefined || bIns !== undefined
    ? {
        top: tIns ?? 4,
        right: rIns ?? 6,
        bottom: bIns ?? 4,
        left: lIns ?? 6,
      }
    : undefined;

  const paragraphs = childElements(txBody, 'p');
  let align: DrawingTextHorizontalAlign | undefined;
  const rawRuns: DrawingTextRun[] = [];
  let fallbackParaStyle: DrawingTextStyle | undefined;

  paragraphs.forEach((pEl, pIdx) => {
    if (pIdx > 0) {
      rawRuns.push({ text: '\n' });
    }
    const pPr = firstChild(pEl, 'pPr');
    if (!align && pPr) {
      const algn = attr(pPr, 'algn');
      if (algn === 'l') align = 'left';
      else if (algn === 'ctr') align = 'center';
      else if (algn === 'r') align = 'right';
    }
    const defRPr = firstChild(pPr, 'defRPr');
    const endParaRPr = firstChild(pEl, 'endParaRPr');
    if (!fallbackParaStyle && (defRPr || endParaRPr)) {
      fallbackParaStyle = readTextRunProps(defRPr ?? endParaRPr, themeColors, defaultFontColor);
    }

    for (const child of childElements(pEl)) {
      if (child.localName === 'r' || child.localName === 'fld') {
        const t = textOf(firstChild(child, 't')) ?? '';
        if (t.length === 0) continue;
        const rPr = firstChild(child, 'rPr') ?? defRPr;
        const style = readTextRunProps(rPr, themeColors, defaultFontColor);
        const hasStyle = Object.keys(style).length > 0;
        rawRuns.push({
          text: t,
          ...(hasStyle && { style }),
        });
      } else if (child.localName === 'br') {
        rawRuns.push({ text: '\n' });
      }
    }
  });

  const normalized = normalizeTextRuns(rawRuns);
  const fullText = normalized.map(r => r.text).join('').slice(0, 32_767);
  const blockStyle: DrawingTextStyle = {
    ...(align && { align }),
    ...(verticalAlign && { verticalAlign }),
    ...(padding && { padding }),
    ...(mappedTransform && { transform: mappedTransform }),
  };

  if (normalized.length === 0) {
    const merged: DrawingTextStyle = { ...(fallbackParaStyle ?? {}), ...blockStyle };
    return {
      ...(Object.keys(merged).length > 0 && { textStyle: merged }),
      ...(hasWordArt && { hasWordArt: true }),
    };
  }

  if (normalized.length === 1) {
    const merged: DrawingTextStyle = {
      ...(normalized[0]!.style ?? {}),
      ...blockStyle,
    };
    return {
      ...(fullText.length > 0 && { text: fullText }),
      ...(Object.keys(merged).length > 0 && { textStyle: merged }),
      ...(hasWordArt && { hasWordArt: true }),
    };
  }

  return {
    ...(fullText.length > 0 && { text: fullText }),
    ...(Object.keys(blockStyle).length > 0 && { textStyle: blockStyle }),
    textRuns: normalized,
    ...(hasWordArt && { hasWordArt: true }),
  };
}

const bevelOoxmlToId: Readonly<Record<string, string>> = {
  circle: 'circle',
  relaxedinset: 'relaxed-inset',
  cross: 'cross',
  coolslant: 'cool-slant',
  angle: 'angle',
  softround: 'soft-round',
  convex: 'convex',
  slope: 'slope',
  divot: 'divot',
  riblet: 'riblet',
  hardedge: 'hard-edge',
  artdeco: 'art-deco',
};

const bevelIdToOoxml: Readonly<Record<string, string>> = {
  circle: 'circle',
  'relaxed-inset': 'relaxedInset',
  cross: 'cross',
  'cool-slant': 'coolSlant',
  angle: 'angle',
  'soft-round': 'softRound',
  convex: 'convex',
  slope: 'slope',
  divot: 'divot',
  riblet: 'riblet',
  'hard-edge': 'hardEdge',
  'art-deco': 'artDeco',
};

const cameraOoxmlToId: Readonly<Record<string, string>> = {
  isometricleftdown: 'iso-left-down',
  isometricrightup: 'iso-right-up',
  isometrictopup: 'iso-top-up',
  isometricbottomdown: 'iso-bottom-down',
  isometricoffaxis1left: 'off-axis-1-left',
  isometricoffaxis1right: 'off-axis-1-right',
  isometricoffaxis1top: 'off-axis-1-top',
  isometricoffaxis2left: 'off-axis-2-left',
  isometricoffaxis2right: 'off-axis-2-right',
  isometricoffaxis2top: 'off-axis-2-top',
  perspectivefront: 'persp-front',
  perspectiveleft: 'persp-left',
  perspectiveright: 'persp-right',
  perspectiveabove: 'persp-above',
  perspectivebelow: 'persp-below',
  perspectiveheroicextremeleftfacing: 'persp-heroic-l',
  perspectiveheroicextremerightfacing: 'persp-heroic-r',
  perspectiverelaxed: 'persp-relaxed',
  perspectiverelaxedmoderately: 'persp-relaxed',
  perspectivecontrastingleftfacing: 'persp-moderately-l',
  perspectivecontrastingrightfacing: 'persp-moderately-r',
  perspectiveaboveleftfacing: 'persp-contrasting',
  obliquetopright: 'oblique-tr',
  obliquetopleft: 'oblique-tl',
  obliquebottomright: 'oblique-br',
  obliquebottomleft: 'oblique-bl',
};

const cameraIdToOoxml: Readonly<Record<string, string>> = {
  'iso-left-down': 'isometricLeftDown',
  'iso-right-up': 'isometricRightUp',
  'iso-top-up': 'isometricTopUp',
  'iso-bottom-down': 'isometricBottomDown',
  'off-axis-1-left': 'isometricOffAxis1Left',
  'off-axis-1-right': 'isometricOffAxis1Right',
  'off-axis-1-top': 'isometricOffAxis1Top',
  'off-axis-2-left': 'isometricOffAxis2Left',
  'off-axis-2-right': 'isometricOffAxis2Right',
  'off-axis-2-top': 'isometricOffAxis2Top',
  'persp-front': 'perspectiveFront',
  'persp-left': 'perspectiveLeft',
  'persp-right': 'perspectiveRight',
  'persp-above': 'perspectiveAbove',
  'persp-below': 'perspectiveBelow',
  'persp-heroic-l': 'perspectiveHeroicExtremeLeftFacing',
  'persp-heroic-r': 'perspectiveHeroicExtremeRightFacing',
  'persp-relaxed': 'perspectiveRelaxed',
  'persp-moderately-l': 'perspectiveContrastingLeftFacing',
  'persp-moderately-r': 'perspectiveContrastingRightFacing',
  'persp-contrasting': 'perspectiveAboveLeftFacing',
  'oblique-tr': 'obliqueTopRight',
  'oblique-tl': 'obliqueTopLeft',
  'oblique-br': 'obliqueBottomRight',
  'oblique-bl': 'obliqueBottomLeft',
};

const textWarpOoxmlToId: Readonly<Record<string, string>> = {
  textarchup: 'arch-up',
  textarchdown: 'arch-down',
  textcircle: 'circle',
  textbutton: 'button',
  textplain: 'square',
  textarchuppour: 'arch-up-pour',
  textarchdownpour: 'arch-down-pour',
  textcirclepour: 'circle-pour',
  textbuttonpour: 'button-pour',
  textcurveup: 'curve-up',
  textcurvedown: 'curve-down',
  textcascadeup: 'cascade-up',
  textcascadedown: 'cascade-down',
  textringinside: 'ring-inside',
  textringoutside: 'ring-outside',
  textchevron: 'chevron-up',
  textchevroninverted: 'chevron-down',
  texttriangle: 'triangle-up',
  texttriangleinverted: 'triangle-down',
  textfaderight: 'fade-right',
  textfadeleft: 'fade-left',
  textfadeup: 'fade-up',
  textfadedown: 'fade-down',
  textslantup: 'slant-up',
  textslantdown: 'slant-down',
  textstop: 'stop',
  textdoublewave1: 'double-wave-1',
  textdoublewave2: 'double-wave-2',
  textwave1: 'wave-1',
  textwave2: 'wave-2',
  textwave4: 'double-wave-2',
  textinflate: 'inflate',
  textdeflate: 'deflate',
  textinflatebottom: 'inflate-bottom',
  textdeflatebottom: 'deflate-bottom',
  textinflatetop: 'inflate-top',
  textdeflatetop: 'deflate-top',
  textdeflateinflate: 'deflate-inflate',
  textdeflateinflatedeflate: 'deflate-inflate-deflate',
  textcanup: 'can-up',
  textcandown: 'can-down',
};

const textWarpIdToOoxml: Readonly<Record<string, string>> = {
  'arch-up': 'textArchUp',
  'arch-down': 'textArchDown',
  circle: 'textCircle',
  button: 'textButton',
  square: 'textPlain',
  'arch-up-pour': 'textArchUpPour',
  'arch-down-pour': 'textArchDownPour',
  'circle-pour': 'textCirclePour',
  'button-pour': 'textButtonPour',
  'curve-up': 'textCurveUp',
  'curve-down': 'textCurveDown',
  'cascade-up': 'textCascadeUp',
  'cascade-down': 'textCascadeDown',
  'ring-inside': 'textRingInside',
  'ring-outside': 'textRingOutside',
  'chevron-up': 'textChevron',
  'chevron-down': 'textChevronInverted',
  'triangle-up': 'textTriangle',
  'triangle-down': 'textTriangleInverted',
  'fade-right': 'textFadeRight',
  'fade-left': 'textFadeLeft',
  'fade-up': 'textFadeUp',
  'fade-down': 'textFadeDown',
  'slant-up': 'textSlantUp',
  'slant-down': 'textSlantDown',
  stop: 'textStop',
  'double-wave-1': 'textDoubleWave1',
  'double-wave-2': 'textDoubleWave2',
  'wave-1': 'textWave1',
  'wave-2': 'textWave2',
  inflate: 'textInflate',
  deflate: 'textDeflate',
  'inflate-bottom': 'textInflateBottom',
  'deflate-bottom': 'textDeflateBottom',
  'inflate-top': 'textInflateTop',
  'deflate-top': 'textDeflateTop',
  'deflate-inflate': 'textDeflateInflate',
  'deflate-inflate-deflate': 'textDeflateInflateDeflate',
  'can-up': 'textCanUp',
  'can-down': 'textCanDown',
};

const outerOctants = ['outer-r', 'outer-br', 'outer-b', 'outer-bl', 'outer-l', 'outer-tl', 'outer-t', 'outer-tr'] as const;
const innerOctants = ['inner-l', 'inner-tl', 'inner-t', 'inner-tr', 'inner-r', 'inner-br', 'inner-b', 'inner-bl'] as const;

function readDrawingEffects(
  spPr: Element | undefined,
  themeColors: readonly string[],
): { readonly effects?: PictureEffects; readonly hasUnsupported3d: boolean } {
  if (!spPr) return { hasUnsupported3d: false };

  let shadow: string | undefined;
  let reflection: string | undefined;
  let glow: PictureGlowEffect | undefined;
  let softEdges: number | undefined;
  let bevel: string | undefined;
  let rotation3d: string | undefined;
  let hasUnsupported3d = false;

  const effectLst = firstChild(spPr, 'effectLst');
  if (effectLst) {
    const outerShdw = firstChild(effectLst, 'outerShdw');
    const innerShdw = firstChild(effectLst, 'innerShdw');
    if (outerShdw) {
      const dirDeg = ((Number(attr(outerShdw, 'dir') ?? '0') / angleUnitPerDeg) % 360 + 360) % 360;
      const dist = Number(attr(outerShdw, 'dist') ?? '0');
      const sy = Number(attr(outerShdw, 'sy') ?? '100000');
      const kx = Number(attr(outerShdw, 'kx') ?? '0');
      if ((Number.isFinite(sy) && sy < 50_000) || (Number.isFinite(kx) && Math.abs(kx) > 0)) {
        if (Math.abs(sy) < 50_000 && Math.abs(kx) < 10_000) shadow = 'persp-below';
        else if (dirDeg >= 180 && dirDeg < 270) shadow = 'persp-ul';
        else if (dirDeg >= 270 || dirDeg === 0) shadow = 'persp-ur';
        else if (dirDeg >= 90 && dirDeg < 180) shadow = 'persp-ll';
        else shadow = 'persp-lr';
      } else if (!Number.isFinite(dist) || dist === 0) {
        shadow = 'outer-c';
      } else {
        const octant = Math.round(dirDeg / 45) % 8;
        shadow = outerOctants[octant];
      }
    } else if (innerShdw) {
      const dirDeg = ((Number(attr(innerShdw, 'dir') ?? '0') / angleUnitPerDeg) % 360 + 360) % 360;
      const dist = Number(attr(innerShdw, 'dist') ?? '0');
      if (!Number.isFinite(dist) || dist === 0) {
        shadow = 'inner-c';
      } else {
        const octant = Math.round(dirDeg / 45) % 8;
        shadow = innerOctants[octant];
      }
    }

    const reflEl = firstChild(effectLst, 'reflection');
    if (reflEl) {
      const distPt = Number(attr(reflEl, 'dist') ?? '0') / emuPerPt;
      const endPosPct = Number(attr(reflEl, 'endPos') ?? '50000') / 1000;
      const offsetTag = !Number.isFinite(distPt) || distPt < 2 ? 'touch' : distPt < 6 ? '4pt' : '8pt';
      const sizeTag = !Number.isFinite(endPosPct) || endPosPct <= 40 ? 'tight' : endPosPct <= 62 ? 'half' : 'full';
      reflection = `${sizeTag}-${offsetTag}`;
    }

    const glowEl = firstChild(effectLst, 'glow');
    if (glowEl) {
      const rad = Number(attr(glowEl, 'rad') ?? '0');
      const color = resolveColorElement(glowEl, themeColors);
      if (color && Number.isFinite(rad) && rad >= 0) {
        glow = {
          colorRgb: color.rgb,
          size: clamp(Math.round(rad / emuPerPt), 0, 150),
        };
      }
    }

    const softEl = firstChild(effectLst, 'softEdge');
    if (softEl) {
      const rad = Number(attr(softEl, 'rad') ?? '0');
      if (Number.isFinite(rad) && rad >= 0) {
        softEdges = clamp(Math.round((rad / emuPerPt) * 10) / 10, 0, 100);
      }
    }
  }

  const scene3d = firstChild(spPr, 'scene3d');
  const sp3d = firstChild(spPr, 'sp3d');
  let format3dDraft: Record<string, unknown> | undefined;
  const ensureFormat3d = () => {
    if (!format3dDraft) format3dDraft = {};
    return format3dDraft;
  };

  if (scene3d) {
    const camera = firstChild(scene3d, 'camera');
    if (camera) {
      const rawPrst = attr(camera, 'prst');
      const prstKey = rawPrst?.toLowerCase();
      if (prstKey === 'orthographicfront') {
        // Default camera; only record custom attributes below
      } else if (prstKey && cameraOoxmlToId[prstKey]) {
        rotation3d = cameraOoxmlToId[prstKey];
        ensureFormat3d().cameraPreset = rotation3d;
      } else if (rawPrst) {
        ensureFormat3d().cameraPreset = rawPrst.slice(0, 64);
      }

      const fovRaw = attr(camera, 'fov');
      if (fovRaw !== undefined) {
        const fovVal = Number(fovRaw) / angleUnitPerDeg;
        if (Number.isFinite(fovVal) && fovVal > 0) {
          ensureFormat3d().fov = clamp(Math.round(fovVal * 100) / 100, 0, 120);
        }
      }

      const rotEl = firstChild(camera, 'rot');
      if (rotEl) {
        const lat = Number(attr(rotEl, 'lat') ?? '0') / angleUnitPerDeg;
        const lon = Number(attr(rotEl, 'lon') ?? '0') / angleUnitPerDeg;
        const rev = Number(attr(rotEl, 'rev') ?? '0') / angleUnitPerDeg;
        if (Number.isFinite(lat) && lat !== 0) ensureFormat3d().rotX = ((lat % 360) + 360) % 360;
        if (Number.isFinite(lon) && lon !== 0) ensureFormat3d().rotY = ((lon % 360) + 360) % 360;
        if (Number.isFinite(rev) && rev !== 0) ensureFormat3d().rotZ = ((rev % 360) + 360) % 360;
      }
    }

    const lightRigEl = firstChild(scene3d, 'lightRig');
    if (lightRigEl) {
      const rawRig = (attr(lightRigEl, 'rig') ?? '').toLowerCase();
      const mappedRig = ooxmlToLightRig[rawRig];
      if (mappedRig) {
        ensureFormat3d().lightRig = mappedRig;
      }
      const rawDir = (attr(lightRigEl, 'dir') ?? '').toLowerCase();
      if (isValidDrawing3dLightDirection(rawDir)) {
        ensureFormat3d().lightDir = rawDir;
      }
      const rigRotEl = firstChild(lightRigEl, 'rot');
      if (rigRotEl) {
        const rev = Number(attr(rigRotEl, 'rev') ?? '0') / angleUnitPerDeg;
        if (Number.isFinite(rev) && rev !== 0) {
          ensureFormat3d().lightAngle = ((rev % 360) + 360) % 360;
        }
      }
    }
  }

  if (sp3d) {
    const readBevelEl = (el: Element | undefined): Drawing3dBevel | undefined => {
      if (!el) return undefined;
      const prstKey = (attr(el, 'prst') ?? 'circle').toLowerCase();
      const mapped: Drawing3dBevelPreset = ooxmlToBevelPreset[prstKey] ?? bevelOoxmlToId[prstKey] as Drawing3dBevelPreset ?? 'circle';
      const wRaw = Number(attr(el, 'w') ?? String(6 * emuPerPt));
      const hRaw = Number(attr(el, 'h') ?? String(2 * emuPerPt));
      const widthPt = Number.isFinite(wRaw) ? clamp(Math.round((wRaw / emuPerPt) * 100) / 100, 0, 1584) : 6;
      const heightPt = Number.isFinite(hRaw) ? clamp(Math.round((hRaw / emuPerPt) * 100) / 100, 0, 1584) : 2;
      return { preset: mapped, widthPt, heightPt };
    };

    const extrusionHRaw = Number(attr(sp3d, 'extrusionH') ?? '0');
    if (Number.isFinite(extrusionHRaw) && extrusionHRaw > 0) {
      ensureFormat3d().extrusionH = clamp(Math.round((extrusionHRaw / emuPerPt) * 100) / 100, 0, 1584);
    }

    const contourWRaw = Number(attr(sp3d, 'contourW') ?? '0');
    if (Number.isFinite(contourWRaw) && contourWRaw > 0) {
      ensureFormat3d().contourW = clamp(Math.round((contourWRaw / emuPerPt) * 100) / 100, 0, 1584);
    }

    const zRaw = Number(attr(sp3d, 'z') ?? '0');
    if (Number.isFinite(zRaw) && zRaw !== 0) {
      ensureFormat3d().distanceFromGroundPt = clamp(Math.round((zRaw / emuPerPt) * 100) / 100, -1584, 1584);
    }

    const prstMaterialRaw = (attr(sp3d, 'prstMaterial') ?? '').toLowerCase();
    if (prstMaterialRaw) {
      const mappedMat = ooxmlToMaterial[prstMaterialRaw];
      if (mappedMat) ensureFormat3d().material = mappedMat;
    }

    const bevelT = readBevelEl(firstChild(sp3d, 'bevelT'));
    if (bevelT) {
      bevel = bevelT.preset;
      ensureFormat3d().topBevel = bevelT;
    }

    const bevelB = readBevelEl(firstChild(sp3d, 'bevelB'));
    if (bevelB) {
      ensureFormat3d().bottomBevel = bevelB;
    }

    const extrusionClr = resolveColorElement(firstChild(sp3d, 'extrusionClr'), themeColors);
    if (extrusionClr?.rgb) {
      ensureFormat3d().extrusionColorRgb = extrusionClr.rgb;
    }

    const contourClr = resolveColorElement(firstChild(sp3d, 'contourClr'), themeColors);
    if (contourClr?.rgb) {
      ensureFormat3d().contourColorRgb = contourClr.rgb;
    }
  }

  const format3d = format3dDraft ? normalizeDrawing3dEffects(format3dDraft as Drawing3dEffects) : undefined;
  const hasAny = Boolean(shadow || reflection || glow || softEdges !== undefined || bevel || rotation3d || format3d);
  if (!hasAny) return { hasUnsupported3d };
  return {
    effects: {
      ...(shadow && { shadow }),
      ...(reflection && { reflection }),
      ...(glow && { glow }),
      ...(softEdges !== undefined && { softEdges }),
      ...(bevel && { bevel }),
      ...(rotation3d && { rotation3d }),
      ...(format3d && { format3d }),
    },
    hasUnsupported3d,
  };
}

const ooxmlArtisticEffectMap: Readonly<Record<string, string>> = {
  artisticMarker: 'marker',
  artisticPencilGrayscale: 'pencil-grayscale',
  artisticPencilSketch: 'pencil-sketch',
  artisticLineDrawing: 'line-drawing',
  artisticChalkSketch: 'chalk-sketch',
  artisticPaintStrokes: 'paint-strokes',
  artisticPaintBrush: 'paint-brush',
  artisticGlowDiffused: 'glow-diffused',
  artisticBlur: 'blur',
  artisticLightScreen: 'light-screen',
  artisticWatercolorSponge: 'watercolor-sponge',
  artisticFilmGrain: 'film-grain',
  artisticMosaicBubbles: 'mosaic-bubbles',
  artisticGlass: 'glass',
  artisticCement: 'cement',
  artisticTexturizer: 'texturizer',
  artisticCrisscrossEtching: 'crisscross-etching',
  artisticPastelsSmooth: 'pastels-smooth',
  artisticPlasticWrap: 'plastic-wrap',
  artisticCutout: 'cutout',
  artisticPhotocopy: 'photocopy',
  artisticGlowEdges: 'glow-edges',
};

export function importDrawings(
  document: WorkbookDocument,
  sheetMetas: readonly ChartSheetMeta[],
  parts: ReadonlyMap<string, Uint8Array>,
  themeColors: readonly string[],
  makeId: IdFactory,
  decodedWdpMedia?: ReadonlyMap<string, Uint8Array>,
): ImportDrawingsResult {
  const importedDrawingParts = new Set<string>();
  const importedMediaParts = new Set<string>();
  const graphicFrames: ImportedDrawingGraphicFrame[] = [];
  let hasUnsupportedDrawings = false;

  const existingMedia = [...(document.media ?? [])];
  const existingDrawings = [...(document.drawings ?? [])];
  const inkStrokesBySheetId = new Map<DocumentId, InkStroke[]>();
  const inkPointsCountBySheetId = new Map<DocumentId, number>();
  for (const s of document.sheets) {
    if (s.inkStrokes?.length) {
      inkStrokesBySheetId.set(s.id, [...s.inkStrokes]);
      inkPointsCountBySheetId.set(
        s.id,
        s.inkStrokes.reduce((sum, st) => sum + st.points.length, 0),
      );
    }
  }
  const mediaByPartKey = new Map<string, MediaAsset>();
  const usedDrawingNames = new Set(existingDrawings.map(d => ordinalNameKey(d.name.trim())));

  const ensureUniqueName = (rawName: string | undefined, fallbackPrefix: string): string => {
    const base = (rawName ?? '').replace(/\0/gu, '').trim().slice(0, 240);
    if (base && !usedDrawingNames.has(ordinalNameKey(base))) {
      usedDrawingNames.add(ordinalNameKey(base));
      return base;
    }
    let idx = 1;
    const prefix = base || fallbackPrefix;
    while (usedDrawingNames.has(ordinalNameKey(`${prefix} ${idx}`))) {
      idx += 1;
    }
    const candidate = `${prefix} ${idx}`;
    usedDrawingNames.add(ordinalNameKey(candidate));
    return candidate;
  };

  const resolveMediaAsset = (
    embedRelId: string | undefined,
    relMap: ReadonlyMap<string, DrawingRel>,
  ): MediaAsset | undefined => {
    if (!embedRelId) return undefined;
    const rel = relMap.get(embedRelId);
    if (!rel || rel.external) return undefined;
    const partKey = rel.target.toLowerCase();
    const existing = mediaByPartKey.get(partKey);
    if (existing) {
      importedMediaParts.add(partKey);
      return existing;
    }
    const decodedWdp = decodedWdpMedia?.get(partKey);
    const rawBytes = decodedWdp ?? parts.get(partKey);
    if (!rawBytes) return undefined;
    const ext = partKey.split('.').pop() ?? '';
    const mimeType = decodedWdp ? 'image/png' : mimeForExtension(ext);
    if (!mimeType) return undefined;
    if (existingMedia.length >= mediaLimits.maxMediaAssets) return undefined;
    try {
      const inspected = inspectMediaBytes(mimeType, rawBytes);
      const finalBytes = inspected.sanitizedBytes ?? rawBytes;
      const dataBase64 = encodeBase64Bytes(finalBytes);
      const rawFileName = rel.target.split('/').pop();
      const fileName = (decodedWdp && rawFileName ? rawFileName.replace(/\.(wdp|jxr|hdp)$/iu, '.png') : rawFileName)?.slice(0, 255);
      const asset: MediaAsset = {
        id: makeId(),
        mimeType,
        dataBase64,
        width: inspected.width,
        height: inspected.height,
        ...(fileName && { fileName }),
      };
      existingMedia.push(asset);
      mediaByPartKey.set(partKey, asset);
      importedMediaParts.add(partKey);
      return asset;
    } catch {
      return undefined;
    }
  };

  const resolveBlipAsset = (
    blipFillEl: Element | undefined,
    relMap: ReadonlyMap<string, DrawingRel>,
  ): {
    readonly asset?: MediaAsset;
    readonly originalAsset?: MediaAsset;
    readonly artisticEffect?: string;
    readonly alpha?: number;
    readonly attempted: boolean;
  } => {
    if (!blipFillEl) return { attempted: false };
    const blip = firstChild(blipFillEl, 'blip');
    if (!blip) return { attempted: false };
    const alphaModFix = firstChild(blip, 'alphaModFix');
    const alphaAttr = alphaModFix ? Number(attr(alphaModFix, 'amt') ?? '') : Number.NaN;
    const alpha = Number.isFinite(alphaAttr) ? clamp(alphaAttr / 100_000, 0, 1) : undefined;

    const svgBlip = descendantElements(blip, 'svgBlip')[0];
    const svgRid = relIdAttr(svgBlip, 'embed');
    const fallbackRid = relIdAttr(blip, 'embed');
    const imgLayer = descendantElements(blip, 'imgLayer')[0];
    const imgLayerRid = relIdAttr(imgLayer, 'embed');
    const originalAsset = imgLayerRid && imgLayerRid !== fallbackRid
      ? resolveMediaAsset(imgLayerRid, relMap)
      : undefined;
    let artisticEffect: string | undefined;
    if (imgLayer) {
      for (const imgEffect of descendantElements(imgLayer, 'imgEffect')) {
        for (const child of childElements(imgEffect)) {
          const mapped = child.localName ? ooxmlArtisticEffectMap[child.localName] : undefined;
          if (mapped) {
            artisticEffect = mapped;
            break;
          }
        }
        if (artisticEffect) break;
      }
    }

    const markPairedImgLayerAccounted = () => {
      if (imgLayerRid && !originalAsset) {
        const imgLayerRel = relMap.get(imgLayerRid);
        if (imgLayerRel && !imgLayerRel.external) importedMediaParts.add(imgLayerRel.target.toLowerCase());
      }
    };

    if (svgRid) {
      const svgAsset = resolveMediaAsset(svgRid, relMap);
      if (svgAsset) {
        // Also mark the paired fallback PNG/JPEG as accounted for so no spurious media warning fires.
        if (fallbackRid) {
          const fbRel = relMap.get(fallbackRid);
          if (fbRel && !fbRel.external) importedMediaParts.add(fbRel.target.toLowerCase());
        }
        markPairedImgLayerAccounted();
        return {
          asset: svgAsset,
          ...(originalAsset && { originalAsset }),
          ...(artisticEffect && { artisticEffect }),
          ...(alpha !== undefined && { alpha }),
          attempted: true,
        };
      }
    }
    if (fallbackRid) {
      const asset = resolveMediaAsset(fallbackRid, relMap);
      if (asset) markPairedImgLayerAccounted();
      return {
        ...(asset && { asset }),
        ...(originalAsset && { originalAsset }),
        ...(artisticEffect && { artisticEffect }),
        ...(alpha !== undefined && { alpha }),
        attempted: true,
      };
    }
    if (originalAsset) {
      return {
        asset: originalAsset,
        ...(artisticEffect && { artisticEffect }),
        ...(alpha !== undefined && { alpha }),
        attempted: true,
      };
    }
    return { attempted: false };
  };

  const sheetById = new Map(document.sheets.map(s => [s.id, s]));
  const existingCharts = document.charts ?? [];

  for (const sheetMeta of sheetMetas) {
    const sheet = sheetById.get(sheetMeta.id);
    if (!sheet) continue;
    const axis = buildSheetAxisModel(sheet);
    let nextZIndex = 1;

    const referencedDrawingRids = new Set(
      childElements(sheetMeta.root, 'drawing')
        .map(el => relIdAttr(el, 'id'))
        .filter((id): id is string => Boolean(id)),
    );

    const seenDrawings = new Set<string>();
    for (const rel of sheetMeta.rels) {
      const isDrawing = rel.type.toLowerCase().endsWith('/drawing') || referencedDrawingRids.has(rel.id);
      if (!isDrawing) continue;
      const drawingKey = rel.target.toLowerCase();
      if (seenDrawings.has(drawingKey)) continue;
      seenDrawings.add(drawingKey);

      const drawingBytes = parts.get(drawingKey);
      if (!drawingBytes) continue;

      let drawingRoot: Element;
      let drawingRels: readonly DrawingRel[];
      try {
        drawingRoot = parseXmlPart(drawingBytes, `Drawing ${rel.target}`).root;
        drawingRels = readDrawingRels(parts, rel.target);
      } catch {
        hasUnsupportedDrawings = true;
        continue;
      }

      const relMap = new Map(drawingRels.map(r => [r.id, r]));
      const anchors = childElements(drawingRoot).filter(el =>
        el.localName === 'twoCellAnchor' || el.localName === 'oneCellAnchor' || el.localName === 'absoluteAnchor');

      let allNonChartImported = true;

      const parseDrawingNode = (
        node: Element,
        rect: PixelRect,
        mode: DrawingPlacementMode,
        rawEndX: number,
        rawEndY: number,
        groupId?: DocumentId,
        parentFlipH = false,
        parentFlipV = false,
      ): boolean => {
        if (existingDrawings.length >= mediaLimits.maxDrawingsPerWorkbook) {
          return false;
        }
        const tag = node.localName;

        if (tag === 'pic') {
          const nvPicPr = firstChild(node, 'nvPicPr');
          const cNvPr = firstChild(nvPicPr, 'cNvPr');
          const cNvPicPr = firstChild(nvPicPr, 'cNvPicPr');
          const picLocks = firstChild(cNvPicPr, 'picLocks');
          const blipFill = firstChild(node, 'blipFill');
          const spPr = firstChild(node, 'spPr');
          if (!spPr || !blipFill) return false;

          const { asset, originalAsset, artisticEffect, alpha, attempted } = resolveBlipAsset(blipFill, relMap);
          if (!asset) {
            if (attempted) return false;
            return false;
          }

          const fx = readDrawingEffects(spPr, themeColors);
          if (fx.hasUnsupported3d) hasUnsupportedDrawings = true;
          const xfrm = readXfrm(firstChild(spPr, 'xfrm'));
          const flipH = parentFlipH !== Boolean(xfrm?.flipH);
          const flipV = parentFlipV !== Boolean(xfrm?.flipV);
          const effectiveRect: PixelRect =
            !groupId && mode !== 'moveAndSize' && xfrm && xfrm.cx > 0 && xfrm.cy > 0
              ? { x: rect.x, y: rect.y, width: xfrm.cx / emuPerPx, height: xfrm.cy / emuPerPx }
              : (rect.width > 0 && rect.height > 0
                ? rect
                : (xfrm && xfrm.cx > 0 && xfrm.cy > 0
                  ? { x: rect.x, y: rect.y, width: xfrm.cx / emuPerPx, height: xfrm.cy / emuPerPx }
                  : rect));
          let picEffects = fx.effects;
          const picPrstGeom = firstChild(spPr, 'prstGeom');
          const picPrst = attr(picPrstGeom, 'prst');
          if (picPrst === 'ellipse') {
            picEffects = { ...(picEffects ?? {}), borderRadius: '50%' };
          } else if (picPrst === 'roundRect') {
            let adj = 16_667;
            const avLst = firstChild(picPrstGeom, 'avLst');
            if (avLst) {
              for (const gd of childElements(avLst, 'gd')) {
                if (attr(gd, 'name') === 'adj') {
                  const match = /^val\s+([+-]?\d+(?:\.\d+)?)$/iu.exec((attr(gd, 'fmla') ?? '').trim());
                  if (match) adj = clamp(Number(match[1]), 0, 50_000);
                  break;
                }
              }
            }
            const radiusPx = Math.round((adj / 100_000) * Math.min(effectiveRect.width, effectiveRect.height));
            if (radiusPx > 0) {
              picEffects = { ...(picEffects ?? {}), borderRadius: `${radiusPx}px` };
            }
          }
          const placement = pixelRectToPlacement(
            effectiveRect,
            sheetMeta.id,
            axis,
            mode,
            xfrm?.rotation,
            flipH,
            flipV,
            nextZIndex++,
          );

          const srcRect = firstChild(blipFill, 'srcRect');
          let crop: PictureCrop | undefined;
          if (srcRect) {
            const pct = (name: string) => {
              const raw = Number(attr(srcRect, name) ?? '0');
              return Number.isFinite(raw) ? clamp(raw / 100_000, 0, 0.9) : 0;
            };
            const top = pct('t');
            const right = pct('r');
            const bottom = pct('b');
            const left = pct('l');
            if (top > 0 || right > 0 || bottom > 0 || left > 0) {
              const scaleV = top + bottom > 0.95 ? 0.95 / (top + bottom) : 1;
              const scaleH = left + right > 0.95 ? 0.95 / (left + right) : 1;
              crop = {
                top: Math.round(top * scaleV * 10_000) / 10_000,
                right: Math.round(right * scaleH * 10_000) / 10_000,
                bottom: Math.round(bottom * scaleV * 10_000) / 10_000,
                left: Math.round(left * scaleH * 10_000) / 10_000,
              };
            }
          }

          const lineInfo = readLineStyle(firstChild(spPr, 'ln'), themeColors);
          const border = lineInfo.border && lineInfo.border.colorRgb ? lineInfo.border : undefined;
          const altText = attr(cNvPr, 'descr')?.replace(/\0/gu, '').slice(0, 2000);
          const hidden = Boolean(cNvPr && isTruthyAttribute(cNvPr, 'hidden'));
          const hyperlink = readHyperlinkFromCNvPr(cNvPr, relMap);
          const lockAspectRatio = picLocks && attr(picLocks, 'noChangeAspect') !== undefined
            ? isTruthyAttribute(picLocks, 'noChangeAspect')
            : undefined;

          const pic: PictureObject = {
            kind: 'picture',
            id: makeId(),
            name: ensureUniqueName(attr(cNvPr, 'name'), 'Picture'),
            mediaId: asset.id,
            ...(originalAsset && originalAsset.id !== asset.id && { originalMediaId: originalAsset.id }),
            placement,
            ...(lockAspectRatio !== undefined && { lockAspectRatio }),
            ...(crop && { crop }),
            ...(border && { border }),
            ...(alpha !== undefined && alpha < 1 && { opacity: alpha }),
            ...(artisticEffect && { adjustments: { artisticEffect } }),
            ...(picEffects && { effects: picEffects }),
            ...(altText && { altText }),
            ...(hyperlink && { hyperlink }),
            ...(groupId && { groupId }),
            ...(hidden && { hidden: true }),
          };
          existingDrawings.push(pic);
          return true;
        }

        if (tag === 'sp') {
          const nvSpPr = firstChild(node, 'nvSpPr');
          const cNvPr = firstChild(nvSpPr, 'cNvPr');
          const cNvSpPr = firstChild(nvSpPr, 'cNvSpPr');
          const spLocks = firstChild(cNvSpPr, 'spLocks');
          const spPr = firstChild(node, 'spPr');
          if (!spPr) return false;

          const prstGeom = firstChild(spPr, 'prstGeom');
          const custGeom = firstChild(spPr, 'custGeom');
          if (!prstGeom && !custGeom) return false;

          const fx = readDrawingEffects(spPr, themeColors);
          if (fx.hasUnsupported3d) hasUnsupportedDrawings = true;
          const xfrm = readXfrm(firstChild(spPr, 'xfrm'));
          const flipH = parentFlipH !== Boolean(xfrm?.flipH);
          const flipV = parentFlipV !== Boolean(xfrm?.flipV);
          const effectiveRect: PixelRect =
            !groupId && mode !== 'moveAndSize' && xfrm && xfrm.cx > 0 && xfrm.cy > 0
              ? { x: rect.x, y: rect.y, width: xfrm.cx / emuPerPx, height: xfrm.cy / emuPerPx }
              : (rect.width > 0 && rect.height > 0
                ? rect
                : (xfrm && xfrm.cx > 0 && xfrm.cy > 0
                  ? { x: rect.x, y: rect.y, width: xfrm.cx / emuPerPx, height: xfrm.cy / emuPerPx }
                  : rect));
          const placement = pixelRectToPlacement(
            effectiveRect,
            sheetMeta.id,
            axis,
            mode,
            xfrm?.rotation,
            flipH,
            flipV,
            nextZIndex++,
          );

          const isTextBox = Boolean(cNvSpPr && isTruthyAttribute(cNvSpPr, 'txBox'));
          const rawPrst = attr(prstGeom, 'prst');
          let preset: ShapePreset = 'rect';
          let customPaths: readonly ShapeCustomSubpath[] | undefined;

          if (custGeom) {
            preset = 'freeformShape';
            customPaths = readCustomGeom(
              custGeom,
              xfrm && xfrm.cx > 0 ? xfrm.cx : Math.round(rect.width * emuPerPx),
              xfrm && xfrm.cy > 0 ? xfrm.cy : Math.round(rect.height * emuPerPx),
            );
          } else if (isTextBox && (!rawPrst || rawPrst === 'rect')) {
            preset = 'textBox';
          } else if (rawPrst && isValidShapePreset(rawPrst)) {
            preset = rawPrst;
          }

          let adjustments: Record<string, number> | undefined;
          const avLst = firstChild(prstGeom, 'avLst');
          if (avLst) {
            const adjEntries: [string, number][] = [];
            for (const gd of childElements(avLst, 'gd')) {
              if (adjEntries.length >= 16) break;
              const nameRaw = attr(gd, 'name')?.trim();
              const fmla = attr(gd, 'fmla')?.trim();
              const match = /^val\s+([+-]?\d+(?:\.\d+)?)$/iu.exec(fmla ?? '');
              if (!nameRaw || !match) continue;
              const num = Number(match[1]);
              if (!Number.isFinite(num)) continue;
              const key = (nameRaw === 'adj' ? 'adj1' : nameRaw).slice(0, 64);
              adjEntries.push([key, clamp(Math.round((num / 100_000) * 10_000) / 10_000, -360, 360)]);
            }
            if (adjEntries.length > 0) {
              adjustments = Object.fromEntries(adjEntries);
            }
          }

          const styleEl = firstChild(node, 'style');
          const styleFillHex = readStyleRefColor(styleEl, 'fillRef', themeColors);
          const styleLineHex = readStyleRefColor(styleEl, 'lnRef', themeColors);
          const styleFontHex = readStyleRefColor(styleEl, 'fontRef', themeColors);

          let fill: DrawingFillStyle | undefined;
          let opacity: number | undefined;
          if (firstChild(spPr, 'noFill')) {
            fill = { kind: 'none' };
          } else if (firstChild(spPr, 'solidFill')) {
            const c = resolveColorElement(firstChild(spPr, 'solidFill'), themeColors);
            if (c) {
              fill = { kind: 'solid', colorRgb: c.rgb };
              if (c.alpha !== undefined && c.alpha < 1) opacity = c.alpha;
            }
          } else if (firstChild(spPr, 'gradFill')) {
            const gsLst = firstChild(firstChild(spPr, 'gradFill'), 'gsLst');
            const firstStop = gsLst ? firstChild(gsLst, 'gs') : undefined;
            const c = resolveColorElement(firstStop, themeColors);
            fill = {
              kind: 'gradient',
              ...(c && { colorRgb: c.rgb }),
            };
          } else if (firstChild(spPr, 'blipFill')) {
            const blipRes = resolveBlipAsset(firstChild(spPr, 'blipFill'), relMap);
            if (blipRes.asset) {
              fill = { kind: 'picture', mediaId: blipRes.asset.id };
              if (blipRes.alpha !== undefined && blipRes.alpha < 1) opacity = blipRes.alpha;
            }
          } else if (styleFillHex) {
            fill = { kind: 'solid', colorRgb: styleFillHex };
          }

          const lineInfo = readLineStyle(firstChild(spPr, 'ln'), themeColors, styleLineHex);
          const outline: DrawingBorderStyle | undefined = lineInfo.isNoFill
            ? { width: 0 }
            : lineInfo.border;
          if (opacity === undefined && lineInfo.alpha !== undefined && lineInfo.alpha < 1) {
            opacity = lineInfo.alpha;
          }

          const txResult = readShapeTxBody(firstChild(node, 'txBody'), themeColors, styleFontHex);
          if (txResult.hasWordArt) hasUnsupportedDrawings = true;

          const altText = attr(cNvPr, 'descr')?.replace(/\0/gu, '').slice(0, 2000);
          const hidden = Boolean(cNvPr && isTruthyAttribute(cNvPr, 'hidden'));
          const hyperlink = readHyperlinkFromCNvPr(cNvPr, relMap);
          const lockAspectRatio = spLocks && attr(spLocks, 'noChangeAspect') !== undefined
            ? isTruthyAttribute(spLocks, 'noChangeAspect')
            : undefined;

          const shape: ShapeObject = {
            kind: 'shape',
            id: makeId(),
            name: ensureUniqueName(attr(cNvPr, 'name'), isTextBox ? 'TextBox' : 'Shape'),
            preset,
            placement,
            ...(fill && { fill }),
            ...(outline && { outline }),
            ...(opacity !== undefined && { opacity }),
            ...(fx.effects && { effects: fx.effects }),
            ...(adjustments && { adjustments }),
            ...(customPaths && { customPaths }),
            ...(txResult.text !== undefined && { text: txResult.text }),
            ...(txResult.textStyle && { textStyle: txResult.textStyle }),
            ...(txResult.textRuns && { textRuns: txResult.textRuns }),
            ...(lockAspectRatio !== undefined && { lockAspectRatio }),
            ...(altText && { altText }),
            ...(hyperlink && { hyperlink }),
            ...(groupId && { groupId }),
            ...(hidden && { hidden: true }),
          };
          existingDrawings.push(shape);
          return true;
        }

        if (tag === 'cxnSp') {
          const nvCxnSpPr = firstChild(node, 'nvCxnSpPr');
          const cNvPr = firstChild(nvCxnSpPr, 'cNvPr');
          const spPr = firstChild(node, 'spPr');
          if (!spPr) return false;

          const fx = readDrawingEffects(spPr, themeColors);
          if (fx.hasUnsupported3d) hasUnsupportedDrawings = true;
          const xfrm = readXfrm(firstChild(spPr, 'xfrm'));
          const prst = attr(firstChild(spPr, 'prstGeom'), 'prst') ?? 'straightConnector1';
          const routing: ConnectorRouting = prst.includes('bentConnector')
            ? 'elbow'
            : prst.includes('curvedConnector')
              ? 'curved'
              : 'straight';

          const flipH = parentFlipH !== Boolean(xfrm?.flipH);
          const flipV = parentFlipV !== Boolean(xfrm?.flipV);
          const x1 = flipH ? rect.x + rect.width : rect.x;
          const x2 = flipH ? rect.x : rect.x + rect.width;
          const y1 = flipV ? rect.y + rect.height : rect.y;
          const y2 = flipV ? rect.y : rect.y + rect.height;
          const normalized = normalizeConnectorEndpoints(x1, y1, x2, y2, 16);

          // Encode flipH/flipV solely in startPoint/endPoint to avoid double-flipping in DrawingOverlay.
          const placement = pixelRectToPlacement(
            normalized.rect,
            sheetMeta.id,
            axis,
            mode,
            xfrm?.rotation,
            false,
            false,
            nextZIndex++,
          );

          const lnEl = firstChild(spPr, 'ln');
          const styleLineHex = readStyleRefColor(firstChild(node, 'style'), 'lnRef', themeColors);
          const lineInfo = readLineStyle(lnEl, themeColors, styleLineHex);
          const startArrow = mapOoxmlArrow(attr(firstChild(lnEl, 'headEnd'), 'type'));
          const endArrow = mapOoxmlArrow(attr(firstChild(lnEl, 'tailEnd'), 'type'));

          let adjustments: Record<string, number> | undefined;
          const avLst = firstChild(firstChild(spPr, 'prstGeom'), 'avLst');
          if (avLst) {
            const gd = firstChild(avLst, 'gd');
            const fmla = attr(gd, 'fmla')?.trim();
            const match = /^val\s+([+-]?\d+(?:\.\d+)?)$/iu.exec(fmla ?? '');
            if (match) {
              const val = Number(match[1]);
              if (Number.isFinite(val)) {
                adjustments = { adj1: clamp(Math.round((val / 100_000) * 10_000) / 10_000, -100, 100) };
              }
            }
          }

          const altText = attr(cNvPr, 'descr')?.replace(/\0/gu, '').slice(0, 2000);
          const hidden = Boolean(cNvPr && isTruthyAttribute(cNvPr, 'hidden'));
          const hyperlink = readHyperlinkFromCNvPr(cNvPr, relMap);

          const connector: ConnectorObject = {
            kind: 'connector',
            id: makeId(),
            name: ensureUniqueName(attr(cNvPr, 'name'), 'Connector'),
            routing,
            placement,
            startPoint: normalized.startPoint,
            endPoint: normalized.endPoint,
            ...(startArrow && startArrow !== 'none' && { startArrow }),
            ...(endArrow && endArrow !== 'none' && { endArrow }),
            ...(lineInfo.border && { outline: lineInfo.border }),
            ...(lineInfo.alpha !== undefined && lineInfo.alpha < 1 && { opacity: lineInfo.alpha }),
            ...(fx.effects && { effects: fx.effects }),
            ...(adjustments && { adjustments }),
            ...(altText && { altText }),
            ...(hyperlink && { hyperlink }),
            ...(groupId && { groupId }),
            ...(hidden && { hidden: true }),
          };
          existingDrawings.push(connector);
          return true;
        }

        if (tag === 'grpSp') {
          const grpSpPr = firstChild(node, 'grpSpPr');
          const xfrmEl = firstChild(grpSpPr, 'xfrm');
          const offEl = firstChild(xfrmEl, 'off');
          const extEl = firstChild(xfrmEl, 'ext');
          const chOffEl = firstChild(xfrmEl, 'chOff');
          const chExtEl = firstChild(xfrmEl, 'chExt');

          const grpFlipH = parentFlipH !== Boolean(xfrmEl && isTruthyAttribute(xfrmEl, 'flipH'));
          const grpFlipV = parentFlipV !== Boolean(xfrmEl && isTruthyAttribute(xfrmEl, 'flipV'));
          const chOffX = Number(attr(chOffEl ?? offEl, 'x') ?? '0');
          const chOffY = Number(attr(chOffEl ?? offEl, 'y') ?? '0');
          const chExtCx = Number(attr(chExtEl ?? extEl, 'cx') ?? String(rect.width * emuPerPx));
          const chExtCy = Number(attr(chExtEl ?? extEl, 'cy') ?? String(rect.height * emuPerPx));

          const safeChW = Number.isFinite(chExtCx) && chExtCx > 0 ? chExtCx : Math.max(1, rect.width * emuPerPx);
          const safeChH = Number.isFinite(chExtCy) && chExtCy > 0 ? chExtCy : Math.max(1, rect.height * emuPerPx);
          const scaleX = (rect.width * emuPerPx) / safeChW;
          const scaleY = (rect.height * emuPerPx) / safeChH;

          const activeGroupId = groupId ?? makeId();
          let groupOk = true;
          let importedChildren = 0;

          const recordGraphicFrame = (gf: Element, frameRect: PixelRect, frameGroupId: DocumentId | undefined): boolean => {
            const graphicData = descendantElements(gf, 'graphicData')[0];
            const uri = (attr(graphicData, 'uri') ?? '').toLowerCase();
            const kind: 'slicer' | 'timeline' | undefined = uri.includes('/timeslicer') || uri.includes('/timeline')
              ? 'timeline'
              : uri.includes('/slicer')
                ? 'slicer'
                : undefined;
            if (!kind) return false;
            const nv = firstChild(gf, 'nvGraphicFramePr');
            const cNvPr = firstChild(nv, 'cNvPr');
            const gfName = attr(cNvPr, 'name')?.trim();
            if (!gfName) return false;
            const placement = pixelRectToPlacement(
              frameRect,
              sheetMeta.id,
              axis,
              'moveOnly',
              0,
              false,
              false,
              nextZIndex++,
            );
            graphicFrames.push({
              sheetId: sheetMeta.id,
              kind,
              name: gfName,
              anchor: {
                row: placement.row,
                column: placement.column,
                offsetX: placement.offsetX,
                offsetY: placement.offsetY,
                width: Math.max(kind === 'timeline' ? 220 : 120, Math.round(placement.width)),
                height: Math.max(kind === 'timeline' ? 96 : 110, Math.round(placement.height)),
              },
              zIndex: placement.zIndex ?? nextZIndex,
              ...(frameGroupId !== undefined ? { groupId: frameGroupId } : {}),
            });
            return true;
          };

          for (const child of childElements(node)) {
            if (child.localName === 'AlternateContent') {
              const choiceEl = firstChild(child, 'Choice');
              const gf = choiceEl ? firstChild(choiceEl, 'graphicFrame') : undefined;
              const gfXfrm = gf ? readXfrm(firstChild(gf, 'xfrm')) : undefined;
              if (gf && gfXfrm) {
                const relX = (gfXfrm.x - (Number.isFinite(chOffX) ? chOffX : 0)) * scaleX / emuPerPx;
                const relY = (gfXfrm.y - (Number.isFinite(chOffY) ? chOffY : 0)) * scaleY / emuPerPx;
                const childW = (gfXfrm.cx * scaleX) / emuPerPx;
                const childH = (gfXfrm.cy * scaleY) / emuPerPx;
                const childX = grpFlipH ? rect.x + rect.width - relX - childW : rect.x + relX;
                const childY = grpFlipV ? rect.y + rect.height - relY - childH : rect.y + relY;
                if (recordGraphicFrame(gf, { x: childX, y: childY, width: childW, height: childH }, activeGroupId)) {
                  importedChildren += 1;
                  continue;
                }
              }
              continue;
            }
            if (child.localName === 'graphicFrame') {
              const gfXfrm = readXfrm(firstChild(child, 'xfrm'));
              if (gfXfrm) {
                const relX = (gfXfrm.x - (Number.isFinite(chOffX) ? chOffX : 0)) * scaleX / emuPerPx;
                const relY = (gfXfrm.y - (Number.isFinite(chOffY) ? chOffY : 0)) * scaleY / emuPerPx;
                const childW = (gfXfrm.cx * scaleX) / emuPerPx;
                const childH = (gfXfrm.cy * scaleY) / emuPerPx;
                const childX = grpFlipH ? rect.x + rect.width - relX - childW : rect.x + relX;
                const childY = grpFlipV ? rect.y + rect.height - relY - childH : rect.y + relY;
                if (recordGraphicFrame(child, { x: childX, y: childY, width: childW, height: childH }, activeGroupId)) {
                  importedChildren += 1;
                  continue;
                }
              }
              continue;
            }
            if (!child.localName || (child.localName !== 'pic' && child.localName !== 'sp' &&
              child.localName !== 'cxnSp' && child.localName !== 'grpSp')) {
              continue;
            }
            const childSpPr = child.localName === 'grpSp' ? firstChild(child, 'grpSpPr') : firstChild(child, 'spPr');
            const childXfrm = readXfrm(firstChild(childSpPr, 'xfrm'));
            if (!childXfrm) {
              groupOk = false;
              continue;
            }
            const relX = (childXfrm.x - (Number.isFinite(chOffX) ? chOffX : 0)) * scaleX / emuPerPx;
            const relY = (childXfrm.y - (Number.isFinite(chOffY) ? chOffY : 0)) * scaleY / emuPerPx;
            const childW = (childXfrm.cx * scaleX) / emuPerPx;
            const childH = (childXfrm.cy * scaleY) / emuPerPx;
            const childX = grpFlipH ? rect.x + rect.width - relX - childW : rect.x + relX;
            const childY = grpFlipV ? rect.y + rect.height - relY - childH : rect.y + relY;
            const childRect: PixelRect = { x: childX, y: childY, width: childW, height: childH };
            const ok = parseDrawingNode(
              child,
              childRect,
              mode,
              childX + childW,
              childY + childH,
              activeGroupId,
              grpFlipH,
              grpFlipV,
            );
            if (ok) importedChildren += 1;
            else groupOk = false;
          }
          return groupOk && importedChildren > 0;
        }

        return false;
      };

      let anchorIndex = 0;
      for (const anchorEl of anchors) {
        anchorIndex++;
        nextZIndex = anchorIndex;
        const bounds = readAnchorBoundsPx(anchorEl, axis);
        const contentChildren = childElements(anchorEl).filter(el =>
          el.localName === 'pic' ||
          el.localName === 'sp' ||
          el.localName === 'cxnSp' ||
          el.localName === 'grpSp' ||
          el.localName === 'graphicFrame' ||
          el.localName === 'AlternateContent');

        if (!bounds || contentChildren.length === 0) {
          allNonChartImported = false;
          hasUnsupportedDrawings = true;
          continue;
        }

        for (const child of contentChildren) {
          if (child.localName === 'AlternateContent') {
            const choiceEl = firstChild(child, 'Choice');
            const contentPartEl = firstChild(choiceEl, 'contentPart');
            const cpRid = relIdAttr(contentPartEl, 'id');
            const cpRel = cpRid ? relMap.get(cpRid) : undefined;
            const inkBytes = cpRel && !cpRel.external ? parts.get(cpRel.target.toLowerCase()) : undefined;
            if (inkBytes && cpRel && cpRel.target.toLowerCase().startsWith('xl/ink/')) {
              const nvContentPartPr = firstChild(contentPartEl, 'nvContentPartPr');
              const cNvPr = firstChild(nvContentPartPr, 'cNvPr');
              const currentStrokes = inkStrokesBySheetId.get(sheetMeta.id) ?? [];
              const currentPoints = inkPointsCountBySheetId.get(sheetMeta.id) ?? 0;
              const name = attr(cNvPr, 'name');
              const altText = attr(cNvPr, 'descr');
              const hidden = Boolean(cNvPr && isTruthyAttribute(cNvPr, 'hidden'));
              const parsedStrokes = parseInkMlPart(
                inkBytes,
                bounds.rect,
                {
                  ...(name ? { name } : {}),
                  ...(altText ? { altText } : {}),
                  ...(hidden ? { hidden } : {}),
                  zIndex: nextZIndex++,
                  remainingStrokes: Math.max(0, inkLimits.maxStrokesPerSheet - currentStrokes.length),
                  remainingPoints: Math.max(0, inkLimits.maxTotalPointsPerSheet - currentPoints),
                },
                makeId,
              );
              if (parsedStrokes && parsedStrokes.length > 0) {
                const updated = [...currentStrokes, ...parsedStrokes];
                inkStrokesBySheetId.set(sheetMeta.id, updated);
                inkPointsCountBySheetId.set(
                  sheetMeta.id,
                  currentPoints + parsedStrokes.reduce((sum, st) => sum + st.points.length, 0),
                );
                // Mark any paired <mc:Fallback> raster image as accounted for so no spurious warning fires.
                const fallbackEl = firstChild(child, 'Fallback');
                for (const blip of descendantElements(fallbackEl ?? child, 'blip')) {
                  if (fallbackEl) {
                    const fbRid = relIdAttr(blip, 'embed');
                    const fbRel = fbRid ? relMap.get(fbRid) : undefined;
                    if (fbRel && !fbRel.external) {
                      importedMediaParts.add(fbRel.target.toLowerCase());
                    }
                  }
                }
                continue;
              }
            }
            const graphicData = descendantElements(choiceEl ?? child, 'graphicData')[0];
            const uri = (attr(graphicData, 'uri') ?? '').toLowerCase();
            if (uri.includes('/chartex') || uri.includes('/chart')) {
              continue;
            }
            if (uri.includes('/slicer') || uri.includes('/timeslicer') || uri.includes('/timeline')) {
              const gf = (choiceEl ?? child) ? firstChild(choiceEl ?? child, 'graphicFrame') : undefined;
              const nv = gf ? firstChild(gf, 'nvGraphicFramePr') : undefined;
              const cNvPr = nv ? firstChild(nv, 'cNvPr') : undefined;
              const gfName = cNvPr ? attr(cNvPr, 'name')?.trim() : undefined;
              if (gfName) {
                const kind: 'slicer' | 'timeline' = uri.includes('/timeslicer') || uri.includes('/timeline') ? 'timeline' : 'slicer';
                const placement = pixelRectToPlacement(bounds.rect, sheetMeta.id, axis, 'moveOnly', 0, false, false, nextZIndex++);
                graphicFrames.push({
                  sheetId: sheetMeta.id,
                  kind,
                  name: gfName,
                  anchor: {
                    row: placement.row,
                    column: placement.column,
                    offsetX: placement.offsetX,
                    offsetY: placement.offsetY,
                    width: Math.max(kind === 'timeline' ? 220 : 120, Math.round(placement.width)),
                    height: Math.max(kind === 'timeline' ? 96 : 110, Math.round(placement.height)),
                  },
                  zIndex: placement.zIndex ?? nextZIndex,
                });
              }
              continue;
            }
            allNonChartImported = false;
            hasUnsupportedDrawings = true;
            continue;
          }
          if (child.localName === 'graphicFrame') {
            const graphicData = descendantElements(child, 'graphicData')[0];
            const uri = (attr(graphicData, 'uri') ?? '').toLowerCase();
            if (uri.includes('/chart') || uri.includes('/slicer') || uri.includes('/timeslicer') || uri.includes('/timeline')) {
              if (uri.includes('/slicer') || uri.includes('/timeslicer') || uri.includes('/timeline')) {
                const nv = firstChild(child, 'nvGraphicFramePr');
                const cNvPr = nv ? firstChild(nv, 'cNvPr') : undefined;
                const gfName = cNvPr ? attr(cNvPr, 'name')?.trim() : undefined;
                if (gfName) {
                  const kind: 'slicer' | 'timeline' = uri.includes('/timeslicer') || uri.includes('/timeline') ? 'timeline' : 'slicer';
                  const placement = pixelRectToPlacement(bounds.rect, sheetMeta.id, axis, 'moveOnly', 0, false, false, nextZIndex++);
                  graphicFrames.push({
                    sheetId: sheetMeta.id,
                    kind,
                    name: gfName,
                    anchor: {
                      row: placement.row,
                      column: placement.column,
                      offsetX: placement.offsetX,
                      offsetY: placement.offsetY,
                      width: Math.max(kind === 'timeline' ? 220 : 120, Math.round(placement.width)),
                      height: Math.max(kind === 'timeline' ? 96 : 110, Math.round(placement.height)),
                    },
                    zIndex: placement.zIndex ?? nextZIndex,
                  });
                }
              }
              continue;
            }
            allNonChartImported = false;
            hasUnsupportedDrawings = true;
            continue;
          }
          const ok = parseDrawingNode(
            child,
            bounds.rect,
            bounds.mode,
            bounds.rawEndX,
            bounds.rawEndY,
          );
          if (!ok) {
            allNonChartImported = false;
            hasUnsupportedDrawings = true;
          }
        }
      }

      if (allNonChartImported) {
        importedDrawingParts.add(drawingKey);
      }
    }
  }

  const updatedSheets = inkStrokesBySheetId.size > 0
    ? document.sheets.map(sheet => {
        const strokes = inkStrokesBySheetId.get(sheet.id);
        return strokes && strokes.length > 0 ? { ...sheet, inkStrokes: strokes } : sheet;
      })
    : document.sheets;

  return {
    document: {
      ...document,
      sheets: updatedSheets,
      ...(existingMedia.length > 0 ? { media: existingMedia } : {}),
      ...(existingDrawings.length > 0 ? { drawings: existingDrawings } : {}),
    },
    importedDrawingParts,
    importedMediaParts,
    hasUnsupportedDrawings,
    graphicFrames,
  };
}

function buildMarkerXml(tag: 'xdr:from' | 'xdr:to', pxX: number, pxY: number, axis: SheetAxisModel): string {
  const col = axisTrackAtPx(axis.columns, axis.defaultColWidth, documentLimits.columns, pxX);
  const row = axisTrackAtPx(axis.rows, axis.defaultRowHeight, documentLimits.rows, pxY);
  const colOff = Math.round((pxX < 0 ? pxX : col.offset) * emuPerPx);
  const rowOff = Math.round((pxY < 0 ? pxY : row.offset) * emuPerPx);
  return `<${tag}><xdr:col>${col.index - 1}</xdr:col><xdr:colOff>${colOff}</xdr:colOff>` +
    `<xdr:row>${row.index - 1}</xdr:row><xdr:rowOff>${rowOff}</xdr:rowOff></${tag}>`;
}

function buildXfrmXml(
  xPx: number,
  yPx: number,
  wPx: number,
  hPx: number,
  rotation?: number,
  flipH?: boolean,
  flipV?: boolean,
): string {
  const rotVal = rotation ? Math.round(rotation * angleUnitPerDeg) : 0;
  const attrs = [
    ...(rotVal !== 0 ? [`rot="${rotVal}"`] : []),
    ...(flipH ? ['flipH="1"'] : []),
    ...(flipV ? ['flipV="1"'] : []),
  ].join(' ');
  const x = Math.round(xPx * emuPerPx);
  const y = Math.round(yPx * emuPerPx);
  const cx = Math.max(0, Math.round(wPx * emuPerPx));
  const cy = Math.max(0, Math.round(hPx * emuPerPx));
  return `<a:xfrm${attrs ? ` ${attrs}` : ''}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
}

function buildLineXml(
  border: DrawingBorderStyle | undefined,
  opacity: number | undefined,
  startArrow?: ConnectorArrowHead,
  endArrow?: ConnectorArrowHead,
): string {
  if (!border && !startArrow && !endArrow) return '';
  if (border?.width === 0 && !border.colorRgb) {
    return '<a:ln><a:noFill/></a:ln>';
  }
  const wAttr = border?.width !== undefined ? ` w="${Math.round(border.width * emuPerPt)}"` : '';
  const alphaXml = opacity !== undefined && opacity < 1 ? `<a:alpha val="${Math.round(opacity * 100_000)}"/>` : '';
  const fillXml = border?.colorRgb
    ? `<a:solidFill><a:srgbClr val="${border.colorRgb}">${alphaXml}</a:srgbClr></a:solidFill>`
    : (border?.width === 0 ? '<a:noFill/>' : '');
  const ooxmlDash = toOoxmlDash(border?.dash);
  const dashXml = ooxmlDash ? `<a:prstDash val="${ooxmlDash}"/>` : '';
  const headXml = toOoxmlArrow(startArrow) ? `<a:headEnd type="${toOoxmlArrow(startArrow)}"/>` : '';
  const tailXml = toOoxmlArrow(endArrow) ? `<a:tailEnd type="${toOoxmlArrow(endArrow)}"/>` : '';
  return `<a:ln${wAttr}>${fillXml}${dashXml}${headXml}${tailXml}</a:ln>`;
}

function buildTextRunPrXml(tag: 'a:rPr' | 'a:endParaRPr', style: DrawingTextStyle): string {
  const attrs: string[] = ['lang="en-US"'];
  if (style.fontSize !== undefined) attrs.push(`sz="${Math.round(style.fontSize * 100)}"`);
  if (style.bold !== undefined) attrs.push(`b="${style.bold ? '1' : '0'}"`);
  if (style.italic !== undefined) attrs.push(`i="${style.italic ? '1' : '0'}"`);
  if (style.underline !== undefined) attrs.push(`u="${style.underline ? 'sng' : 'none'}"`);
  const fillXml = style.colorRgb ? `<a:solidFill><a:srgbClr val="${style.colorRgb}"/></a:solidFill>` : '';
  const fontXml = style.fontFamily ? `<a:latin typeface="${escapeAttribute(style.fontFamily)}"/>` : '';
  const inner = `${fillXml}${fontXml}`;
  return inner ? `<${tag} ${attrs.join(' ')}>${inner}</${tag}>` : `<${tag} ${attrs.join(' ')}/>`;
}

function buildEffectsXml(effects: PictureEffects | undefined): string {
  if (!effects) return '';
  const lstParts: string[] = [];

  if (effects.glow && effects.glow.size > 0) {
    lstParts.push(
      `<a:glow rad="${Math.round(effects.glow.size * emuPerPt)}">` +
      `<a:srgbClr val="${effects.glow.colorRgb}"><a:alpha val="40000"/></a:srgbClr>` +
      `</a:glow>`,
    );
  }
  if (effects.shadow && effects.shadow !== 'none') {
    const s = effects.shadow ?? '';
    if (s.startsWith('inner-')) {
      const idx = innerOctants.indexOf(s as (typeof innerOctants)[number]);
      if (s === 'inner-c' || idx < 0) {
        lstParts.push('<a:innerShdw blurRad="101600" dist="0"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:innerShdw>');
      } else {
        lstParts.push(`<a:innerShdw blurRad="101600" dist="63500" dir="${idx * 45 * angleUnitPerDeg}"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:innerShdw>`);
      }
    } else if (s.startsWith('persp-')) {
      const dir = s === 'persp-ul'
        ? 225 * angleUnitPerDeg
        : s === 'persp-ur'
          ? 315 * angleUnitPerDeg
          : s === 'persp-ll'
            ? 135 * angleUnitPerDeg
            : s === 'persp-lr'
              ? 45 * angleUnitPerDeg
              : 90 * angleUnitPerDeg;
      const sy = s === 'persp-below' ? 23_000 : -23_000;
      const kx = s === 'persp-ul' || s === 'persp-lr' ? 240_000 : s === 'persp-ur' || s === 'persp-ll' ? -240_000 : 0;
      lstParts.push(
        `<a:outerShdw blurRad="152400" dist="127000" dir="${dir}" sy="${sy}"${kx !== 0 ? ` kx="${kx}"` : ''}>` +
        '<a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr></a:outerShdw>',
      );
    } else {
      const idx = outerOctants.indexOf(s as (typeof outerOctants)[number]);
      if (s === 'outer-c' || idx < 0) {
        lstParts.push('<a:outerShdw blurRad="101600" dist="0" algn="ctr"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw>');
      } else {
        lstParts.push(`<a:outerShdw blurRad="101600" dist="76200" dir="${idx * 45 * angleUnitPerDeg}"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw>`);
      }
    }
  }
  if (effects.reflection && effects.reflection !== 'none') {
    const [sizeTag, offsetTag] = effects.reflection.split('-');
    const endPos = sizeTag === 'tight' ? 32_000 : sizeTag === 'full' ? 75_000 : 50_000;
    const dist = offsetTag === '8pt' ? 101_600 : offsetTag === '4pt' ? 50_800 : 0;
    lstParts.push(`<a:reflection blurRad="6350" stA="45000" endPos="${endPos}" dist="${dist}" dir="5400000" sy="-100000"/>`);
  }
  if (effects.softEdges !== undefined && effects.softEdges > 0) {
    lstParts.push(`<a:softEdge rad="${Math.round(effects.softEdges * emuPerPt)}"/>`);
  }

  const effectLstXml = lstParts.length > 0 ? `<a:effectLst>${lstParts.join('')}</a:effectLst>` : '';
  const f3d = effects.format3d;
  const hasBevelFallback = Boolean(effects.bevel && effects.bevel !== 'none' && bevelIdToOoxml[effects.bevel]);
  const hasRotFallback = Boolean(effects.rotation3d && effects.rotation3d !== 'none' && cameraIdToOoxml[effects.rotation3d]);
  const needsScene3d = Boolean(
    hasRotFallback ||
    hasBevelFallback ||
    f3d?.cameraPreset ||
    f3d?.rotX || f3d?.rotY || f3d?.rotZ || f3d?.fov ||
    f3d?.lightRig || f3d?.lightDir || f3d?.lightAngle ||
    f3d?.topBevel || f3d?.bottomBevel || f3d?.extrusionH || f3d?.contourW || f3d?.material,
  );
  let scene3dXml = '';
  if (needsScene3d) {
    const camId = f3d?.cameraPreset ?? effects.rotation3d;
    const camPrst = (camId && camId !== 'none' && cameraIdToOoxml[camId]) ? cameraIdToOoxml[camId] : 'orthographicFront';
    const fovAttr = f3d?.fov && f3d.fov > 0 ? ` fov="${Math.round(f3d.fov * angleUnitPerDeg)}"` : '';
    const hasCamRot = Boolean(f3d?.rotX || f3d?.rotY || f3d?.rotZ);
    const camXml = hasCamRot
      ? `<a:camera prst="${camPrst}"${fovAttr}><a:rot lat="${Math.round((f3d?.rotX ?? 0) * angleUnitPerDeg)}" lon="${Math.round((f3d?.rotY ?? 0) * angleUnitPerDeg)}" rev="${Math.round((f3d?.rotZ ?? 0) * angleUnitPerDeg)}"/></a:camera>`
      : `<a:camera prst="${camPrst}"${fovAttr}/>`;
    const rigVal = f3d?.lightRig ? lightRigToOoxml[f3d.lightRig] : 'threePt';
    const dirVal: Drawing3dLightDirection = f3d?.lightDir ?? 't';
    const rigXml = f3d?.lightAngle
      ? `<a:lightRig rig="${rigVal}" dir="${dirVal}"><a:rot lat="0" lon="0" rev="${Math.round(f3d.lightAngle * angleUnitPerDeg)}"/></a:lightRig>`
      : `<a:lightRig rig="${rigVal}" dir="${dirVal}"/>`;
    scene3dXml = `<a:scene3d>${camXml}${rigXml}</a:scene3d>`;
  }

  let sp3dXml = '';
  const hasSp3d = Boolean(
    hasBevelFallback ||
    f3d?.topBevel || f3d?.bottomBevel ||
    f3d?.extrusionH || f3d?.extrusionColorRgb ||
    f3d?.contourW || f3d?.contourColorRgb ||
    f3d?.material || f3d?.distanceFromGroundPt,
  );
  if (hasSp3d) {
    const attrs: string[] = [];
    if (f3d?.distanceFromGroundPt) attrs.push(`z="${Math.round(f3d.distanceFromGroundPt * emuPerPt)}"`);
    if (f3d?.extrusionH && f3d.extrusionH > 0) attrs.push(`extrusionH="${Math.round(f3d.extrusionH * emuPerPt)}"`);
    if (f3d?.contourW && f3d.contourW > 0) attrs.push(`contourW="${Math.round(f3d.contourW * emuPerPt)}"`);
    if (f3d?.material) attrs.push(`prstMaterial="${materialToOoxml[f3d.material]}"`);
    const children: string[] = [];
    if (f3d?.topBevel) {
      children.push(
        `<a:bevelT w="${Math.round(f3d.topBevel.widthPt * emuPerPt)}" h="${Math.round(f3d.topBevel.heightPt * emuPerPt)}" prst="${bevelPresetToOoxml[f3d.topBevel.preset]}"/>`,
      );
    } else if (hasBevelFallback && effects.bevel) {
      children.push(`<a:bevelT w="76200" h="25400" prst="${bevelIdToOoxml[effects.bevel]}"/>`);
    }
    if (f3d?.bottomBevel) {
      children.push(
        `<a:bevelB w="${Math.round(f3d.bottomBevel.widthPt * emuPerPt)}" h="${Math.round(f3d.bottomBevel.heightPt * emuPerPt)}" prst="${bevelPresetToOoxml[f3d.bottomBevel.preset]}"/>`,
      );
    }
    if (f3d?.extrusionColorRgb) {
      children.push(`<a:extrusionClr><a:srgbClr val="${f3d.extrusionColorRgb}"/></a:extrusionClr>`);
    }
    if (f3d?.contourColorRgb) {
      children.push(`<a:contourClr><a:srgbClr val="${f3d.contourColorRgb}"/></a:contourClr>`);
    }
    const attrStr = attrs.length > 0 ? ` ${attrs.join(' ')}` : '';
    sp3dXml = children.length > 0 ? `<a:sp3d${attrStr}>${children.join('')}</a:sp3d>` : `<a:sp3d${attrStr}/>`;
  }
  return `${effectLstXml}${scene3dXml}${sp3dXml}`;
}

function buildTxBodyXml(shape: ShapeObject): string {
  const ts = shape.textStyle;
  const hasText = Boolean(shape.text && shape.text.length > 0);
  const hasStyle = Boolean(ts && Object.keys(ts).length > 0);
  if (!hasText && !hasStyle && (!shape.textRuns || shape.textRuns.length === 0)) return '';

  const anchor = ts?.verticalAlign === 'top'
    ? 't'
    : ts?.verticalAlign === 'bottom'
      ? 'b'
      : ts?.verticalAlign === 'middle'
        ? 'ctr'
        : undefined;
  const padAttrs = ts?.padding
    ? ` lIns="${Math.round(ts.padding.left * emuPerPx)}" tIns="${Math.round(ts.padding.top * emuPerPx)}"` +
      ` rIns="${Math.round(ts.padding.right * emuPerPx)}" bIns="${Math.round(ts.padding.bottom * emuPerPx)}"`
    : (() => {
        const padX = Math.min(6, Math.max(1, Math.floor(shape.placement.width * 0.05)));
        const padY = Math.min(4, Math.max(1, Math.floor(shape.placement.height * 0.08)));
        const insX = Math.round(padX * emuPerPx);
        const insY = Math.round(padY * emuPerPx);
        return ` lIns="${insX}" tIns="${insY}" rIns="${insX}" bIns="${insY}"`;
      })();
  const warpOoxml = ts?.transform ? textWarpIdToOoxml[ts.transform] : undefined;
  const warpXml = warpOoxml ? `<a:prstTxWarp prst="${warpOoxml}"><a:avLst/></a:prstTxWarp>` : '';
  const bodyPr = warpXml
    ? `<a:bodyPr wrap="square"${anchor ? ` anchor="${anchor}"` : ''}${padAttrs}>${warpXml}</a:bodyPr>`
    : `<a:bodyPr wrap="square"${anchor ? ` anchor="${anchor}"` : ''}${padAttrs}/>`;

  const algn = ts?.align === 'left'
    ? 'l'
    : ts?.align === 'center'
      ? 'ctr'
      : ts?.align === 'right'
        ? 'r'
        : undefined;
  const pPrXml = algn ? `<a:pPr algn="${algn}"/>` : '';

  const runs = resolvedTextRuns(shape.text ?? '', shape.textRuns);
  // Split runs at '\n' into paragraphs so line breaks round-trip cleanly as <a:p> elements.
  const paragraphs: DrawingTextRun[][] = [[]];
  for (const run of runs) {
    const parts = run.text.split('\n');
    parts.forEach((part, idx) => {
      if (idx > 0) paragraphs.push([]);
      if (part.length > 0) {
        paragraphs[paragraphs.length - 1]!.push({
          text: part,
          ...(run.style && { style: run.style }),
        });
      }
    });
  }

  const pXml = paragraphs.map(pRuns => {
    const rXml = pRuns.map(run => {
      const merged: DrawingTextStyle = { ...(ts ?? {}), ...(run.style ?? {}) };
      const rPr = buildTextRunPrXml('a:rPr', merged);
      return `<a:r>${rPr}<a:t>${escapeText(run.text)}</a:t></a:r>`;
    }).join('');
    const endPr = buildTextRunPrXml('a:endParaRPr', ts ?? {});
    return `<a:p>${pPrXml}${rXml}${endPr}</a:p>`;
  }).join('');

  return `<xdr:txBody>${bodyPr}<a:lstStyle/>${pXml}</xdr:txBody>`;
}

export function buildWorkbookDrawingsExport(
  document: WorkbookDocument,
  slicerNameOverrides?: ReadonlyMap<string, string>,
  timelineNameOverrides?: ReadonlyMap<string, string>,
): WorkbookDrawingsExport {
  const drawings = document.drawings ?? [];
  const slicers = document.slicers ?? [];
  const timelines = document.timelines ?? [];
  const exportableCharts = (document.charts ?? []).filter(chart => isExportableOoxmlChart(chart));
  const hasAnyInk = document.sheets.some(sheet => (sheet.inkStrokes?.length ?? 0) > 0);
  if (drawings.length === 0 && slicers.length === 0 && timelines.length === 0 && exportableCharts.length === 0 && !hasAnyInk) {
    return { sheetDrawings: [], mediaParts: [], mediaExtensions: [], inkParts: [], chartParts: [] };
  }

  const inkParts: ExportedInkPart[] = [];
  let nextInkNum = 1;
  const chartParts: ExportedChartPart[] = [];
  let nextChartNum = 1;

  const mediaById = new Map((document.media ?? []).map(m => [m.id, m]));
  const mediaPartMap = new Map<string, { readonly path: string; readonly extension: string; readonly mimeType: MediaMimeType; readonly bytes: Uint8Array }>();
  const mediaExtensionsMap = new Map<string, MediaMimeType>();
  let nextMediaNum = 1;

  const ensureExportedMedia = (mediaId: string): { readonly path: string; readonly relativeTarget: string } | undefined => {
    const existing = mediaPartMap.get(mediaId);
    if (existing) {
      return { path: existing.path, relativeTarget: `../media/${existing.path.split('/').pop()}` };
    }
    const asset = mediaById.get(mediaId);
    if (!asset) return undefined;
    const bytes = decodeBase64Bytes(asset.dataBase64);
    const ext = extensionForMime(asset.mimeType);
    const fileName = `image${nextMediaNum++}.${ext}`;
    const path = `xl/media/${fileName}`;
    mediaPartMap.set(mediaId, { path, extension: ext, mimeType: asset.mimeType, bytes });
    mediaExtensionsMap.set(ext, asset.mimeType);
    return { path, relativeTarget: `../media/${fileName}` };
  };

  const sheetDrawings: ExportedDrawingSheetPart[] = [];
  let nextDrawingNum = 1;

  document.sheets.forEach((sheet, sheetIndex) => {
    const sheetItems = drawings
      .filter(d => d.placement.sheetId === sheet.id)
      .sort((a, b) => (a.placement.zIndex ?? 0) - (b.placement.zIndex ?? 0));
    const sheetSlicers = slicers
      .filter(s => s.sheetId === sheet.id)
      .sort((a, b) => (a.zIndex ?? 0) - (b.zIndex ?? 0));
    const sheetTimelines = timelines
      .filter(t => t.sheetId === sheet.id)
      .sort((a, b) => (a.zIndex ?? 0) - (b.zIndex ?? 0));
    const sheetCharts = exportableCharts
      .filter(c => c.placement.sheetId === sheet.id)
      .sort((a, b) => (a.placement.zIndex ?? 0) - (b.placement.zIndex ?? 0));
    const sheetInk = [...(sheet.inkStrokes ?? [])]
      .sort((a, b) => (a.zIndex ?? 0) - (b.zIndex ?? 0));
    if (
      sheetItems.length === 0 &&
      sheetSlicers.length === 0 &&
      sheetTimelines.length === 0 &&
      sheetCharts.length === 0 &&
      sheetInk.length === 0
    ) return;

    const drawingNumber = nextDrawingNum++;
    const drawingPath = `xl/drawings/drawing${drawingNumber}.xml`;
    const axis = buildSheetAxisModel(sheet);

    let nextShapeNum = 2;
    let nextRelNum = 1;
    const rels: string[] = [];
    const mediaRelById = new Map<string, string>();

    const registerImageRel = (mediaId: string): string | undefined => {
      const existing = mediaRelById.get(mediaId);
      if (existing) return existing;
      const exported = ensureExportedMedia(mediaId);
      if (!exported) return undefined;
      const rid = `rId${nextRelNum++}`;
      mediaRelById.set(mediaId, rid);
      rels.push(`<Relationship Id="${rid}" Type="${imageRelType}" Target="${exported.relativeTarget}"/>`);
      return rid;
    };

    const registerHyperlink = (link: DrawingHyperlink | undefined): string => {
      if (!link) return '';
      const tooltipAttr = link.tooltip ? ` tooltip="${escapeAttribute(link.tooltip)}"` : '';
      if (link.target) {
        const rid = `rId${nextRelNum++}`;
        rels.push(`<Relationship Id="${rid}" Type="${hyperlinkRelType}" Target="${escapeAttribute(link.target)}" TargetMode="External"/>`);
        return `<a:hlinkClick r:id="${rid}"${tooltipAttr}/>`;
      }
      if (link.location) {
        const rid = `rId${nextRelNum++}`;
        rels.push(`<Relationship Id="${rid}" Type="${hyperlinkRelType}" Target="#${escapeAttribute(link.location)}"/>`);
        return `<a:hlinkClick r:id="${rid}"${tooltipAttr}/>`;
      }
      return '';
    };

    const emitCNvPr = (item: DrawingObject): string => {
      const id = nextShapeNum++;
      const descr = item.altText ? ` descr="${escapeAttribute(item.altText)}"` : '';
      const hidden = item.hidden ? ' hidden="1"' : '';
      const hlinkXml = registerHyperlink(item.hyperlink);
      return hlinkXml
        ? `<xdr:cNvPr id="${id}" name="${escapeAttribute(item.name)}"${descr}${hidden}>${hlinkXml}</xdr:cNvPr>`
        : `<xdr:cNvPr id="${id}" name="${escapeAttribute(item.name)}"${descr}${hidden}/>`;
    };

    const emitItem = (item: DrawingObject, rect: PixelRect): { readonly xml: string; readonly bounds: PixelRect } => {
      if (item.kind === 'picture') {
        const rid = registerImageRel(item.mediaId);
        const locksXml = item.lockAspectRatio !== undefined
          ? `<a:picLocks noChangeAspect="${item.lockAspectRatio ? '1' : '0'}"/>`
          : '';
        const alphaXml = item.opacity !== undefined && item.opacity < 1
          ? `<a:alphaModFix amt="${Math.round(item.opacity * 100_000)}"/>`
          : '';
        const blipXml = rid
          ? (alphaXml ? `<a:blip r:embed="${rid}">${alphaXml}</a:blip>` : `<a:blip r:embed="${rid}"/>`)
          : '<a:blip/>';
        const srcRectXml = item.crop && (item.crop.top > 0 || item.crop.right > 0 || item.crop.bottom > 0 || item.crop.left > 0)
          ? `<a:srcRect l="${Math.round(item.crop.left * 100_000)}" t="${Math.round(item.crop.top * 100_000)}"` +
            ` r="${Math.round(item.crop.right * 100_000)}" b="${Math.round(item.crop.bottom * 100_000)}"/>`
          : '';
        const xfrmXml = buildXfrmXml(
          rect.x,
          rect.y,
          rect.width,
          rect.height,
          item.placement.rotation,
          item.placement.flipH,
          item.placement.flipV,
        );
        const lnXml = buildLineXml(item.border, item.opacity);
        const fxXml = buildEffectsXml(item.effects);
        const buildPictureGeomXml = (borderRadius: string | undefined, width: number, height: number): string => {
          if (!borderRadius) return '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
          const trimmed = borderRadius.trim();
          if (trimmed.endsWith('%')) {
            const pct = Number.parseFloat(trimmed);
            if (!Number.isFinite(pct) || pct <= 0) return '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
            if (pct >= 50) return '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>';
            const adj = clamp(Math.round((pct / 100) * 100_000), 0, 50_000);
            return `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${adj}"/></a:avLst></a:prstGeom>`;
          }
          const px = Number.parseFloat(trimmed);
          if (Number.isFinite(px) && px > 0) {
            const minDim = Math.max(1, Math.min(width, height));
            const adj = clamp(Math.round((px / minDim) * 100_000), 0, 50_000);
            return `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${adj}"/></a:avLst></a:prstGeom>`;
          }
          return '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
        };
        const picGeomXml = buildPictureGeomXml(item.effects?.borderRadius, rect.width, rect.height);
        const xml = `<xdr:pic>` +
          `<xdr:nvPicPr>${emitCNvPr(item)}<xdr:cNvPicPr>${locksXml}</xdr:cNvPicPr></xdr:nvPicPr>` +
          `<xdr:blipFill>${blipXml}${srcRectXml}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
          `<xdr:spPr>${xfrmXml}${picGeomXml}${lnXml}${fxXml}</xdr:spPr>` +
          `</xdr:pic>`;
        return { xml, bounds: rect };
      }

      if (item.kind === 'shape') {
        const isTextBox = item.preset === 'textBox';
        const locksXml = item.lockAspectRatio !== undefined
          ? `<a:spLocks noChangeAspect="${item.lockAspectRatio ? '1' : '0'}"/>`
          : '';
        const cNvSpPr = isTextBox
          ? `<xdr:cNvSpPr txBox="1">${locksXml}</xdr:cNvSpPr>`
          : (locksXml ? `<xdr:cNvSpPr>${locksXml}</xdr:cNvSpPr>` : '<xdr:cNvSpPr/>');
        const xfrmXml = buildXfrmXml(
          rect.x,
          rect.y,
          rect.width,
          rect.height,
          item.placement.rotation,
          item.placement.flipH,
          item.placement.flipV,
        );

        let geomXml: string;
        if (item.customPaths && item.customPaths.length > 0) {
          const w = 100_000;
          const h = 100_000;
          const pathsXml = item.customPaths.map(sub => {
            const cmds = sub.points.map((pt, idx) => {
              const px = Math.round(pt.x * w);
              const py = Math.round(pt.y * h);
              if (idx === 0) return `<a:moveTo><a:pt x="${px}" y="${py}"/></a:moveTo>`;
              if (pt.kind === 'cubic' && pt.cp1 && pt.cp2) {
                return `<a:cubicBezTo>` +
                  `<a:pt x="${Math.round(pt.cp1.x * w)}" y="${Math.round(pt.cp1.y * h)}"/>` +
                  `<a:pt x="${Math.round(pt.cp2.x * w)}" y="${Math.round(pt.cp2.y * h)}"/>` +
                  `<a:pt x="${px}" y="${py}"/>` +
                  `</a:cubicBezTo>`;
              }
              return `<a:lnTo><a:pt x="${px}" y="${py}"/></a:lnTo>`;
            }).join('') + (sub.closed ? '<a:close/>' : '');
            const attrs = [
              `w="${w}"`,
              `h="${h}"`,
              ...(sub.noFill ? ['fill="none"'] : []),
              ...(sub.noStroke ? ['stroke="0"'] : []),
            ].join(' ');
            return `<a:path ${attrs}>${cmds}</a:path>`;
          }).join('');
          geomXml = `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>${pathsXml}</a:pathLst></a:custGeom>`;
        } else {
          const ooxmlPrst = isTextBox ? 'rect' : item.preset;
          const avNames = getEcmaPresetAdjustmentNames(ooxmlPrst);
          const mapSingleAdj = avNames !== undefined && avNames.includes('adj') && !avNames.includes('adj1');
          const avXml = item.adjustments && Object.keys(item.adjustments).length > 0
            ? `<a:avLst>${Object.entries(item.adjustments).map(([k, v]) => {
              const name = mapSingleAdj && k === 'adj1' ? 'adj' : k;
              return `<a:gd name="${escapeAttribute(name)}" fmla="val ${Math.round(v * 100_000)}"/>`;
            }).join('')}</a:avLst>`
            : '<a:avLst/>';
          geomXml = `<a:prstGeom prst="${escapeAttribute(ooxmlPrst)}">${avXml}</a:prstGeom>`;
        }

        const alphaXml = item.opacity !== undefined && item.opacity < 1
          ? `<a:alpha val="${Math.round(item.opacity * 100_000)}"/>`
          : '';
        let fillXml = '';
        if (item.fill?.kind === 'none') {
          fillXml = '<a:noFill/>';
        } else if (item.fill?.kind === 'solid' && item.fill.colorRgb) {
          fillXml = `<a:solidFill><a:srgbClr val="${item.fill.colorRgb}">${alphaXml}</a:srgbClr></a:solidFill>`;
        } else if (item.fill?.kind === 'gradient') {
          const c = item.fill.colorRgb ?? '4472C4';
          fillXml = `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${c}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${c}"/></a:gs></a:gsLst></a:gradFill>`;
        } else if (item.fill?.kind === 'picture' && item.fill.mediaId) {
          const rid = registerImageRel(item.fill.mediaId);
          if (rid) {
            fillXml = `<a:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`;
          }
        }
        const lnXml = buildLineXml(item.outline, item.opacity);
        const fxXml = buildEffectsXml(item.effects);
        const txBodyXml = buildTxBodyXml(item);
        const xml = `<xdr:sp>` +
          `<xdr:nvSpPr>${emitCNvPr(item)}${cNvSpPr}</xdr:nvSpPr>` +
          `<xdr:spPr>${xfrmXml}${geomXml}${fillXml}${lnXml}${fxXml}</xdr:spPr>` +
          txBodyXml +
          `</xdr:sp>`;
        return { xml, bounds: rect };
      }

      // ConnectorObject
      const effSx = item.placement.flipH ? 1 - item.startPoint.x : item.startPoint.x;
      const effSy = item.placement.flipV ? 1 - item.startPoint.y : item.startPoint.y;
      const effEx = item.placement.flipH ? 1 - item.endPoint.x : item.endPoint.x;
      const effEy = item.placement.flipV ? 1 - item.endPoint.y : item.endPoint.y;
      const px1 = rect.x + effSx * rect.width;
      const py1 = rect.y + effSy * rect.height;
      const px2 = rect.x + effEx * rect.width;
      const py2 = rect.y + effEy * rect.height;
      const bx = Math.min(px1, px2);
      const by = Math.min(py1, py2);
      const bw = Math.abs(px2 - px1);
      const bh = Math.abs(py2 - py1);
      const ooxmlFlipH = px2 < px1;
      const ooxmlFlipV = py2 < py1;
      const prst = item.routing === 'elbow'
        ? 'bentConnector3'
        : item.routing === 'curved'
          ? 'curvedConnector3'
          : 'straightConnector1';
      const avXml = item.adjustments && Object.keys(item.adjustments).length > 0
        ? `<a:avLst>${Object.entries(item.adjustments).map(([k, v]) =>
          `<a:gd name="${escapeAttribute(k)}" fmla="val ${Math.round(v * 100_000)}"/>`).join('')}</a:avLst>`
        : '<a:avLst/>';
      const xfrmXml = buildXfrmXml(bx, by, bw, bh, item.placement.rotation, ooxmlFlipH, ooxmlFlipV);
      const lnXml = buildLineXml(item.outline, item.opacity, item.startArrow, item.endArrow);
      const fxXml = buildEffectsXml(item.effects);
      const xml = `<xdr:cxnSp>` +
        `<xdr:nvCxnSpPr>${emitCNvPr(item)}<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>` +
        `<xdr:spPr>${xfrmXml}<a:prstGeom prst="${prst}">${avXml}</a:prstGeom>${lnXml}${fxXml}</xdr:spPr>` +
        `</xdr:cxnSp>`;
      return { xml, bounds: { x: bx, y: by, width: bw, height: bh } };
    };

    const buildClampedFromMarker = (
      anchor: { readonly row: number; readonly column: number; readonly offsetX: number; readonly offsetY: number } | undefined,
      fallbackX: number,
      fallbackY: number,
    ): string => {
      if (!anchor || anchor.offsetX < 0 || anchor.offsetY < 0) {
        return buildMarkerXml('xdr:from', fallbackX, fallbackY, axis);
      }
      const colSize = axis.columns.find(d => d.index === anchor.column)?.hidden
        ? 0
        : (axis.columns.find(d => d.index === anchor.column)?.size ?? axis.defaultColWidth);
      const rowSize = axis.rows.find(d => d.index === anchor.row)?.hidden
        ? 0
        : (axis.rows.find(d => d.index === anchor.row)?.size ?? axis.defaultRowHeight);
      const clampedX = Math.min(anchor.offsetX, Math.max(0, colSize - 1));
      const clampedY = Math.min(anchor.offsetY, Math.max(0, rowSize - 1));
      return `<xdr:from><xdr:col>${anchor.column - 1}</xdr:col><xdr:colOff>${Math.round(clampedX * emuPerPx)}</xdr:colOff>` +
        `<xdr:row>${anchor.row - 1}</xdr:row><xdr:rowOff>${Math.round(clampedY * emuPerPx)}</xdr:rowOff></xdr:from>`;
    };

    const wrapAnchor = (
      contentXml: string,
      bounds: PixelRect,
      mode: DrawingPlacementMode,
      fromAnchor?: { readonly row: number; readonly column: number; readonly offsetX: number; readonly offsetY: number },
    ): string => {
      const endX = bounds.x + bounds.width;
      const endY = bounds.y + bounds.height;
      if (mode === 'freeFloating') {
        const posX = Math.round(bounds.x * emuPerPx);
        const posY = Math.round(bounds.y * emuPerPx);
        const cx = Math.max(0, Math.round(bounds.width * emuPerPx));
        const cy = Math.max(0, Math.round(bounds.height * emuPerPx));
        return `<xdr:absoluteAnchor>` +
          `<xdr:pos x="${posX}" y="${posY}"/><xdr:ext cx="${cx}" cy="${cy}"/>` +
          `${contentXml}<xdr:clientData/></xdr:absoluteAnchor>`;
      }
      if (mode === 'moveOnly') {
        const cx = Math.max(0, Math.round(bounds.width * emuPerPx));
        const cy = Math.max(0, Math.round(bounds.height * emuPerPx));
        return `<xdr:oneCellAnchor>` +
          `${buildClampedFromMarker(fromAnchor, bounds.x, bounds.y)}` +
          `<xdr:ext cx="${cx}" cy="${cy}"/>` +
          `${contentXml}<xdr:clientData/></xdr:oneCellAnchor>`;
      }
      return `<xdr:twoCellAnchor editAs="twoCell">` +
        `${buildClampedFromMarker(fromAnchor, bounds.x, bounds.y)}` +
        `${buildMarkerXml('xdr:to', endX, endY, axis)}` +
        `${contentXml}<xdr:clientData/></xdr:twoCellAnchor>`;
    };

    type GroupableEntry =
      | { readonly kind: 'drawing'; readonly obj: DrawingObject; readonly groupId?: DocumentId; readonly zIndex: number; readonly mode: DrawingPlacementMode; readonly fromAnchor: { readonly row: number; readonly column: number; readonly offsetX: number; readonly offsetY: number }; readonly rect: PixelRect }
      | { readonly kind: 'slicer'; readonly obj: SlicerDocument; readonly groupId?: DocumentId; readonly zIndex: number; readonly mode: DrawingPlacementMode; readonly fromAnchor: { readonly row: number; readonly column: number; readonly offsetX: number; readonly offsetY: number }; readonly rect: PixelRect }
      | { readonly kind: 'timeline'; readonly obj: TimelineDocument; readonly groupId?: DocumentId; readonly zIndex: number; readonly mode: DrawingPlacementMode; readonly fromAnchor: { readonly row: number; readonly column: number; readonly offsetX: number; readonly offsetY: number }; readonly rect: PixelRect };

    const toFilterAnchor = (anchor: { readonly row: number; readonly column: number; readonly offsetX?: number; readonly offsetY?: number; readonly width: number; readonly height: number }) => ({
      sheetId: sheet.id,
      row: anchor.row,
      column: anchor.column,
      offsetX: anchor.offsetX ?? 0,
      offsetY: anchor.offsetY ?? 0,
      width: anchor.width,
      height: anchor.height,
    });

    const groupable: GroupableEntry[] = [
      ...sheetItems.map((obj): GroupableEntry => ({
        kind: 'drawing',
        obj,
        ...(obj.groupId !== undefined ? { groupId: obj.groupId } : {}),
        zIndex: obj.placement.zIndex ?? 0,
        mode: obj.placement.mode ?? 'moveAndSize',
        fromAnchor: obj.placement,
        rect: placementToPixelRect(obj.placement, axis),
      })),
      ...sheetSlicers.map((obj): GroupableEntry => {
        const placement = toFilterAnchor(obj.anchor);
        return {
          kind: 'slicer',
          obj,
          ...(obj.groupId !== undefined ? { groupId: obj.groupId } : {}),
          zIndex: obj.zIndex ?? 0,
          mode: 'moveOnly',
          fromAnchor: placement,
          rect: placementToPixelRect(placement, axis),
        };
      }),
      ...sheetTimelines.map((obj): GroupableEntry => {
        const placement = toFilterAnchor(obj.anchor);
        return {
          kind: 'timeline',
          obj,
          ...(obj.groupId !== undefined ? { groupId: obj.groupId } : {}),
          zIndex: obj.zIndex ?? 0,
          mode: 'moveOnly',
          fromAnchor: placement,
          rect: placementToPixelRect(placement, axis),
        };
      }),
    ].sort((a, b) => a.zIndex - b.zIndex);

    const emitGroupable = (entry: GroupableEntry, inGroup: boolean): { readonly xml: string; readonly bounds: PixelRect } => {
      if (entry.kind === 'drawing') {
        return emitItem(entry.obj, entry.rect);
      }
      const frameId = nextShapeNum++;
      const boundsEmu = inGroup
        ? {
            x: Math.round(entry.rect.x * emuPerPx),
            y: Math.round(entry.rect.y * emuPerPx),
            cx: Math.max(emuPerPx, Math.round(entry.rect.width * emuPerPx)),
            cy: Math.max(emuPerPx, Math.round(entry.rect.height * emuPerPx)),
          }
        : undefined;
      const xml = entry.kind === 'slicer'
        ? buildSlicerGraphicFrameInnerXml(entry.obj, frameId, boundsEmu, slicerNameOverrides?.get(entry.obj.id))
        : buildTimelineGraphicFrameInnerXml(entry.obj, frameId, boundsEmu, timelineNameOverrides?.get(entry.obj.id));
      return { xml, bounds: entry.rect };
    };

    const groupCounts = new Map<string, number>();
    for (const entry of groupable) {
      if (entry.groupId) {
        groupCounts.set(entry.groupId, (groupCounts.get(entry.groupId) ?? 0) + 1);
      }
    }

    const anchorEntries: { readonly zIndex: number; readonly order: number; readonly xml: string }[] = [];
    let nextOrder = 0;
    const emittedGroups = new Set<string>();

    for (const entry of groupable) {
      const gid = entry.groupId;
      if (gid && (groupCounts.get(gid) ?? 0) >= 2) {
        if (emittedGroups.has(gid)) continue;
        emittedGroups.add(gid);
        const members = groupable.filter(d => d.groupId === gid);
        const rendered = members.map(m => emitGroupable(m, true));
        let minX = rendered[0]!.bounds.x;
        let minY = rendered[0]!.bounds.y;
        let maxX = minX + rendered[0]!.bounds.width;
        let maxY = minY + rendered[0]!.bounds.height;
        for (let i = 1; i < rendered.length; i++) {
          const b = rendered[i]!.bounds;
          minX = Math.min(minX, b.x);
          minY = Math.min(minY, b.y);
          maxX = Math.max(maxX, b.x + b.width);
          maxY = Math.max(maxY, b.y + b.height);
        }
        const unionBounds: PixelRect = {
          x: minX,
          y: minY,
          width: Math.max(1, maxX - minX),
          height: Math.max(1, maxY - minY),
        };
        const ux = Math.round(unionBounds.x * emuPerPx);
        const uy = Math.round(unionBounds.y * emuPerPx);
        const ucx = Math.round(unionBounds.width * emuPerPx);
        const ucy = Math.round(unionBounds.height * emuPerPx);
        const grpId = nextShapeNum++;
        const grpXml = `<xdr:grpSp>` +
          `<xdr:nvGrpSpPr><xdr:cNvPr id="${grpId}" name="Group ${grpId}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>` +
          `<xdr:grpSpPr><a:xfrm><a:off x="${ux}" y="${uy}"/><a:ext cx="${ucx}" cy="${ucy}"/>` +
          `<a:chOff x="${ux}" y="${uy}"/><a:chExt cx="${ucx}" cy="${ucy}"/></a:xfrm></xdr:grpSpPr>` +
          rendered.map(r => r.xml).join('') +
          `</xdr:grpSp>`;
        anchorEntries.push({
          zIndex: Math.max(...members.map(m => m.zIndex)),
          order: nextOrder++,
          xml: wrapAnchor(grpXml, unionBounds, members[0]!.mode),
        });
        continue;
      }

      const rendered = emitGroupable(entry, false);
      anchorEntries.push({
        zIndex: entry.zIndex,
        order: nextOrder++,
        xml: wrapAnchor(rendered.xml, rendered.bounds, entry.mode, entry.fromAnchor),
      });
    }

    for (const chart of sheetCharts) {
      const chartNum = nextChartNum++;
      const useChartEx = isChartExType(chart.chartType);
      const chartFileName = useChartEx ? `chartEx${chartNum}.xml` : `chart${chartNum}.xml`;
      const chartPath = `xl/charts/${chartFileName}`;
      const rId = `rId${nextRelNum++}`;
      const shapeId = nextShapeNum++;
      chartParts.push({
        path: chartPath,
        xml: useChartEx ? buildChartExXml(document, chart) : buildChartXml(document, chart),
        ...(useChartEx && { isChartEx: true }),
      });
      rels.push(
        `<Relationship Id="${rId}" Type="${useChartEx ? chartExRelType : chartRelType}" Target="../charts/${chartFileName}"/>`,
      );
      const isOnChartSheet = sheet.kind === 'chartsheet';
      const rect = placementToPixelRect(chart.placement, axis);
      const frameXml = useChartEx
        ? `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">` +
          `<mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">` +
          `<xdr:graphicFrame macro="">` +
          `<xdr:nvGraphicFramePr><xdr:cNvPr id="${shapeId}" name="${escapeAttribute(chart.name)}"/><xdr:cNvGraphicFramePr${isOnChartSheet ? '><a:graphicFrameLocks noGrp="1"/></xdr:cNvGraphicFramePr>' : '/>'}</xdr:nvGraphicFramePr>` +
          `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
          `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex">` +
          `<cx:chart xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" xmlns:r="${relationshipNamespace}" r:id="${rId}"/>` +
          `</a:graphicData></a:graphic></xdr:graphicFrame>` +
          `</mc:Choice>` +
          `<mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr>` +
          `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(rect.width * emuPerPx)}" cy="${Math.round(rect.height * emuPerPx)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
          `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr sz="1100"/><a:t>This chart isn&apos;t available in your version of Excel.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback>` +
          `</mc:AlternateContent>`
        : `<xdr:graphicFrame macro="">` +
          `<xdr:nvGraphicFramePr><xdr:cNvPr id="${shapeId}" name="${escapeAttribute(chart.name)}"/><xdr:cNvGraphicFramePr${isOnChartSheet ? '><a:graphicFrameLocks noGrp="1"/></xdr:cNvGraphicFramePr>' : '/>'}</xdr:nvGraphicFramePr>` +
          `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
          `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
          `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${relationshipNamespace}" r:id="${rId}"/>` +
          `</a:graphicData></a:graphic></xdr:graphicFrame>`;
      anchorEntries.push({
        zIndex: chart.placement.zIndex ?? 0,
        order: nextOrder++,
        xml: isOnChartSheet
          ? `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="8568151" cy="5828082"/>${frameXml}<xdr:clientData/></xdr:absoluteAnchor>`
          : wrapAnchor(frameXml, rect, chart.placement.mode ?? 'moveAndSize', chart.placement),
      });
    }

    for (const stroke of sheetInk) {
      const inkNum = nextInkNum++;
      const inkPath = `xl/ink/ink${inkNum}.xml`;
      const rId = `rId${nextRelNum++}`;
      const shapeId = nextShapeNum++;
      const bounds = inkStrokeBounds(stroke);
      inkParts.push({ path: inkPath, xml: buildInkMlXml(stroke) });
      rels.push(
        `<Relationship Id="${rId}" Type="${customXmlRelType}" Target="../ink/ink${inkNum}.xml"/>`,
      );
      const cpXml = buildInkContentPartXml(rId, shapeId, stroke, bounds);
      const endX = bounds.x + bounds.width;
      const endY = bounds.y + bounds.height;
      anchorEntries.push({
        zIndex: stroke.zIndex ?? 0,
        order: nextOrder++,
        xml: `<xdr:twoCellAnchor editAs="oneCell">` +
          `${buildMarkerXml('xdr:from', bounds.x, bounds.y, axis)}` +
          `${buildMarkerXml('xdr:to', endX, endY, axis)}` +
          `${cpXml}<xdr:clientData/></xdr:twoCellAnchor>`,
      });
    }

    anchorEntries.sort((a, b) => (a.zIndex - b.zIndex) || (a.order - b.order));
    const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<xdr:wsDr xmlns:xdr="${xdrNamespace}" xmlns:a="${aNamespace}" xmlns:r="${relationshipNamespace}">` +
      anchorEntries.map(e => e.xml).join('') +
      '</xdr:wsDr>';

    let relsPath: string | undefined;
    let relsXml: string | undefined;
    if (rels.length > 0) {
      relsPath = `xl/drawings/_rels/drawing${drawingNumber}.xml.rels`;
      relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        `<Relationships xmlns="${packageRelationshipNamespace}">` +
        rels.join('') +
        '</Relationships>';
    }

    sheetDrawings.push({
      sheetIndex,
      drawingNumber,
      drawingPath,
      ...(relsPath && { relsPath }),
      xml,
      ...(relsXml && { relsXml }),
    });
  });

  const mediaParts: ExportedMediaPart[] = [...mediaPartMap.values()];
  const mediaExtensions = [...mediaExtensionsMap.entries()].map(([extension, mimeType]) => ({
    extension,
    mimeType,
  }));

  return { sheetDrawings, mediaParts, mediaExtensions, inkParts, chartParts };
}
