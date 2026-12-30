import { documentLimits, DocumentError, type DocumentId, type WorkbookDocument } from './workbook';
import type { Drawing3dEffects } from './drawing-3d';
import type { ThemeColorRef } from './theme';
import {
  connectorDisplayNamePrefix,
  shapeDisplayNamePrefix,
  type ConnectorArrowHead,
  type ConnectorRouting,
  type ShapePreset,
} from './shape-geometry';

export * from './drawing-3d';

export const mediaLimits = Object.freeze({
  maxBytes: 16 * 1024 * 1024,
  maxSvgBytes: 4 * 1024 * 1024,
  maxDimension: 16_384,
  maxPixels: 16_000_000,
  maxDrawingsPerWorkbook: 1000,
  maxMediaAssets: 500,
});

export const mediaMimeTypes = [
  'image/png',
  'image/jpeg',
  'image/webp',
  'image/svg+xml',
] as const;

export type MediaMimeType = (typeof mediaMimeTypes)[number];

export interface MediaAsset {
  readonly id: DocumentId;
  readonly mimeType: MediaMimeType;
  readonly dataBase64: string;
  readonly width: number;
  readonly height: number;
  readonly fileName?: string;
}

export type DrawingPlacementMode = 'moveAndSize' | 'moveOnly' | 'freeFloating';

export interface DrawingPlacement {
  readonly sheetId: DocumentId;
  readonly row: number;
  readonly column: number;
  readonly offsetX: number;
  readonly offsetY: number;
  readonly width: number;
  readonly height: number;
  readonly mode?: DrawingPlacementMode;
  readonly zIndex?: number;
  readonly rotation?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
}

export interface PictureCrop {
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly left: number;
}

export const drawingLineDashes = [
  'solid',
  'roundDot',
  'squareDot',
  'dash',
  'dashDot',
  'longDash',
  'longDashDot',
  'longDashDotDot',
] as const;

export type DrawingLineDash = (typeof drawingLineDashes)[number];

export const drawingLineSketches = ['none', 'curved', 'freehand', 'scribble'] as const;

export type DrawingLineSketch = (typeof drawingLineSketches)[number];

export interface DrawingBorderStyle {
  readonly colorRgb?: string;
  readonly colorTheme?: ThemeColorRef;
  readonly width?: number;
  readonly dash?: DrawingLineDash;
  readonly sketch?: DrawingLineSketch;
  readonly transparency?: number;
}

export interface PictureAdjustments {
  readonly sharpness?: number;
  readonly brightness?: number;
  readonly contrast?: number;
  readonly saturation?: number;
  readonly temperature?: number;
  readonly recolor?: string;
  readonly artisticEffect?: string;
}

export interface PictureGlowEffect {
  readonly colorRgb: string;
  readonly size: number;
}

export interface DrawingHyperlink {
  readonly target?: string;
  readonly location?: string;
  readonly tooltip?: string;
}

export interface PictureEffects {
  readonly preset?: string;
  readonly shadow?: string;
  readonly reflection?: string;
  readonly glow?: PictureGlowEffect;
  readonly softEdges?: number;
  readonly bevel?: string;
  readonly rotation3d?: string;
  readonly borderRadius?: string;
  readonly format3d?: Drawing3dEffects;
}

export interface PictureObject {
  readonly kind: 'picture';
  readonly id: DocumentId;
  readonly name: string;
  readonly mediaId: DocumentId;
  readonly originalMediaId?: DocumentId;
  readonly placement: DrawingPlacement;
  readonly inCell?: boolean;
  readonly lockAspectRatio?: boolean;
  readonly crop?: PictureCrop;
  readonly border?: DrawingBorderStyle;
  readonly opacity?: number;
  readonly altText?: string;
  readonly decorative?: boolean;
  readonly hyperlink?: DrawingHyperlink;
  readonly adjustments?: PictureAdjustments;
  readonly effects?: PictureEffects;
  readonly groupId?: DocumentId;
  readonly hidden?: boolean;
}

export interface DrawingFillStyle {
  readonly kind: 'solid' | 'none' | 'gradient' | 'texture' | 'picture';
  readonly colorRgb?: string;
  readonly colorTheme?: ThemeColorRef;
  readonly gradientVariant?: string;
  readonly textureId?: string;
  readonly mediaId?: DocumentId;
  readonly transparency?: number;
}

export type DrawingTextHorizontalAlign = 'left' | 'center' | 'right';
export type DrawingTextVerticalAlign = 'top' | 'middle' | 'bottom';

export interface DrawingTextPadding {
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly left: number;
}

export interface DrawingTextStyle {
  readonly fontFamily?: string;
  readonly fontSize?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly colorRgb?: string;
  readonly colorTheme?: ThemeColorRef;
  readonly transparency?: number;
  readonly outlineColorRgb?: string;
  readonly outlineTransparency?: number;
  readonly shadow?: 'none' | 'drop' | 'glow';
  readonly glowColorRgb?: string;
  readonly shadowPreset?: string;
  readonly reflection?: string;
  readonly glow?: PictureGlowEffect;
  readonly bevel?: string;
  readonly rotation3d?: string;
  readonly transform?: string;
  readonly align?: DrawingTextHorizontalAlign;
  readonly verticalAlign?: DrawingTextVerticalAlign;
  readonly padding?: DrawingTextPadding;
}

export interface DrawingTextRun {
  readonly text: string;
  readonly style?: DrawingTextStyle;
}

export interface ShapeCustomPoint {
  readonly x: number;
  readonly y: number;
}

export interface ShapeCustomVertex {
  readonly x: number;
  readonly y: number;
  readonly cp1?: ShapeCustomPoint;
  readonly cp2?: ShapeCustomPoint;
  readonly kind?: 'line' | 'cubic';
}

export interface ShapeCustomSubpath {
  readonly points: readonly ShapeCustomVertex[];
  readonly closed: boolean;
  readonly fillRule?: 'evenodd' | 'nonzero';
  readonly noFill?: boolean;
  readonly noStroke?: boolean;
}

export interface ShapeObject {
  readonly kind: 'shape';
  readonly id: DocumentId;
  readonly name: string;
  readonly preset: ShapePreset;
  readonly placement: DrawingPlacement;
  readonly fill?: DrawingFillStyle;
  readonly outline?: DrawingBorderStyle;
  readonly opacity?: number;
  readonly effects?: PictureEffects;
  readonly adjustments?: Readonly<Record<string, number>>;
  readonly customPaths?: readonly ShapeCustomSubpath[];
  readonly text?: string;
  readonly textStyle?: DrawingTextStyle;
  readonly textRuns?: readonly DrawingTextRun[];
  readonly lockAspectRatio?: boolean;
  readonly altText?: string;
  readonly decorative?: boolean;
  readonly hyperlink?: DrawingHyperlink;
  readonly groupId?: DocumentId;
  readonly hidden?: boolean;
}

export interface DefaultShapeStyle {
  readonly fill: DrawingFillStyle;
  readonly outline: DrawingBorderStyle;
  readonly textColorRgb: string;
  readonly textStyle?: DrawingTextStyle;
  readonly opacity?: number;
  readonly effects?: PictureEffects;
}

export interface ConnectorPoint {
  readonly x: number;
  readonly y: number;
}

export interface ConnectorObject {
  readonly kind: 'connector';
  readonly id: DocumentId;
  readonly name: string;
  readonly routing: ConnectorRouting;
  readonly placement: DrawingPlacement;
  readonly startPoint: ConnectorPoint;
  readonly endPoint: ConnectorPoint;
  readonly startArrow?: ConnectorArrowHead;
  readonly endArrow?: ConnectorArrowHead;
  readonly outline?: DrawingBorderStyle;
  readonly opacity?: number;
  readonly effects?: PictureEffects;
  readonly adjustments?: Readonly<Record<string, number>>;
  readonly altText?: string;
  readonly decorative?: boolean;
  readonly hyperlink?: DrawingHyperlink;
  readonly groupId?: DocumentId;
  readonly hidden?: boolean;
}

export type DrawingObject = PictureObject | ShapeObject | ConnectorObject;

export function isValidMediaMimeType(value: unknown): value is MediaMimeType {
  return typeof value === 'string' && (mediaMimeTypes as readonly string[]).includes(value);
}

export function isValidDrawingLineDash(value: unknown): value is DrawingLineDash {
  return typeof value === 'string' && (drawingLineDashes as readonly string[]).includes(value);
}

export function extensionForMime(mimeType: MediaMimeType): string {
  switch (mimeType) {
    case 'image/png': return 'png';
    case 'image/jpeg': return 'jpg';
    case 'image/webp': return 'webp';
    case 'image/svg+xml': return 'svg';
  }
}

export function mimeForExtension(ext: string): MediaMimeType | undefined {
  switch (ext.trim().toLowerCase().replace(/^\./u, '')) {
    case 'png': return 'image/png';
    case 'jpg':
    case 'jpeg': return 'image/jpeg';
    case 'webp': return 'image/webp';
    case 'svg': return 'image/svg+xml';
    default: return undefined;
  }
}

function nextUniqueDrawingName(document: WorkbookDocument, prefix: string): string {
  const existing = new Set((document.drawings ?? []).map(item => item.name.trim().toUpperCase()));
  let index = 1;
  while (existing.has(`${prefix.toUpperCase()} ${index}`)) {
    index += 1;
  }
  return `${prefix} ${index}`;
}

export function nextPictureName(document: WorkbookDocument): string {
  return nextUniqueDrawingName(document, 'Picture');
}

export function nextShapeName(document: WorkbookDocument, preset: ShapePreset): string {
  return nextUniqueDrawingName(document, shapeDisplayNamePrefix(preset));
}

export function nextConnectorName(document: WorkbookDocument, routing: ConnectorRouting): string {
  return nextUniqueDrawingName(document, connectorDisplayNamePrefix(routing));
}

export function pruneUnreferencedMedia(
  media: readonly MediaAsset[] | undefined,
  drawings: readonly DrawingObject[] | undefined,
): readonly MediaAsset[] | undefined {
  if (!media || media.length === 0) return undefined;
  if (!drawings || drawings.length === 0) return undefined;
  const usedIds = new Set<DocumentId>();
  for (const item of drawings) {
    if (item.kind === 'picture') {
      usedIds.add(item.mediaId);
      if (item.originalMediaId) usedIds.add(item.originalMediaId);
    } else if (item.kind === 'shape' && item.fill?.kind === 'picture' && item.fill.mediaId) {
      usedIds.add(item.fill.mediaId);
    }
  }
  if (usedIds.size === 0) return undefined;
  const kept = media.filter(asset => usedIds.has(asset.id));
  return kept.length > 0 ? kept : undefined;
}

const base64Alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
const base64Lookup = new Int16Array(128).fill(-1);
for (let i = 0; i < base64Alphabet.length; i++) {
  base64Lookup[base64Alphabet.charCodeAt(i)] = i;
}

export function encodeBase64Bytes(bytes: Uint8Array): string {
  if (bytes.length === 0) return '';
  const chunks: string[] = [];
  for (let i = 0; i < bytes.length; i += 3) {
    const b0 = bytes[i]!;
    const has1 = i + 1 < bytes.length;
    const has2 = i + 2 < bytes.length;
    const b1 = has1 ? bytes[i + 1]! : 0;
    const b2 = has2 ? bytes[i + 2]! : 0;
    const triplet = (b0 << 16) | (b1 << 8) | b2;
    chunks.push(
      base64Alphabet[(triplet >>> 18) & 0x3f]! +
      base64Alphabet[(triplet >>> 12) & 0x3f]! +
      (has1 ? base64Alphabet[(triplet >>> 6) & 0x3f]! : '=') +
      (has2 ? base64Alphabet[triplet & 0x3f]! : '='),
    );
  }
  return chunks.join('');
}

export function decodeBase64Bytes(base64: string, maxBytes: number = mediaLimits.maxBytes): Uint8Array {
  const cleaned = base64.replace(/\s+/gu, '');
  if (cleaned.length === 0 || cleaned.length % 4 !== 0) {
    throw new DocumentError('Invalid base64 media payload.');
  }
  const padding = cleaned.endsWith('==') ? 2 : cleaned.endsWith('=') ? 1 : 0;
  const byteLength = (cleaned.length / 4) * 3 - padding;
  if (byteLength <= 0 || byteLength > maxBytes) {
    throw new DocumentError('Media payload exceeds size limit.');
  }
  const out = new Uint8Array(byteLength);
  let outOffset = 0;
  for (let i = 0; i < cleaned.length; i += 4) {
    const c0 = cleaned.charCodeAt(i);
    const c1 = cleaned.charCodeAt(i + 1);
    const c2 = cleaned.charCodeAt(i + 2);
    const c3 = cleaned.charCodeAt(i + 3);
    const v0 = c0 < 128 ? base64Lookup[c0]! : -1;
    const v1 = c1 < 128 ? base64Lookup[c1]! : -1;
    const isLast = i + 4 === cleaned.length;
    const v2 = c2 === 61 && isLast && padding >= 1 ? 0 : (c2 < 128 ? base64Lookup[c2]! : -1);
    const v3 = c3 === 61 && isLast && padding >= 2 || (c3 === 61 && isLast && padding === 1)
      ? 0
      : (c3 < 128 ? base64Lookup[c3]! : -1);
    if (v0 < 0 || v1 < 0 || v2 < 0 || v3 < 0) {
      throw new DocumentError('Invalid base64 character in media payload.');
    }
    const triplet = (v0 << 18) | (v1 << 12) | (v2 << 6) | v3;
    out[outOffset++] = (triplet >>> 16) & 0xff;
    if (outOffset < byteLength) out[outOffset++] = (triplet >>> 8) & 0xff;
    if (outOffset < byteLength) out[outOffset++] = triplet & 0xff;
  }
  return out;
}

function encodeUtf8Bytes(text: string): Uint8Array {
  const bytes: number[] = [];
  for (let i = 0; i < text.length; i++) {
    let code = text.charCodeAt(i);
    if (code >= 0xd800 && code <= 0xdbff && i + 1 < text.length) {
      const low = text.charCodeAt(i + 1);
      if (low >= 0xdc00 && low <= 0xdfff) {
        code = 0x10000 + ((code - 0xd800) << 10) + (low - 0xdc00);
        i += 1;
      }
    }
    if (code <= 0x7f) {
      bytes.push(code);
    } else if (code <= 0x7ff) {
      bytes.push(0xc0 | (code >>> 6), 0x80 | (code & 0x3f));
    } else if (code <= 0xffff) {
      bytes.push(0xe0 | (code >>> 12), 0x80 | ((code >>> 6) & 0x3f), 0x80 | (code & 0x3f));
    } else {
      bytes.push(
        0xf0 | (code >>> 18),
        0x80 | ((code >>> 12) & 0x3f),
        0x80 | ((code >>> 6) & 0x3f),
        0x80 | (code & 0x3f),
      );
    }
  }
  return new Uint8Array(bytes);
}

function decodeUtf8Bytes(bytes: Uint8Array): string {
  const chunks: string[] = [];
  let i = 0;
  while (i < bytes.length) {
    const b0 = bytes[i++]!;
    if (b0 === 0) throw new DocumentError('SVG payload contains NUL byte.');
    if (b0 <= 0x7f) {
      chunks.push(String.fromCharCode(b0));
    } else if ((b0 & 0xe0) === 0xc0) {
      if (i >= bytes.length) throw new DocumentError('Truncated UTF-8 sequence in SVG.');
      const b1 = bytes[i++]!;
      if ((b1 & 0xc0) !== 0x80) throw new DocumentError('Invalid UTF-8 sequence in SVG.');
      const code = ((b0 & 0x1f) << 6) | (b1 & 0x3f);
      if (code < 0x80) throw new DocumentError('Overlong UTF-8 sequence in SVG.');
      chunks.push(String.fromCharCode(code));
    } else if ((b0 & 0xf0) === 0xe0) {
      if (i + 1 >= bytes.length) throw new DocumentError('Truncated UTF-8 sequence in SVG.');
      const b1 = bytes[i++]!;
      const b2 = bytes[i++]!;
      if ((b1 & 0xc0) !== 0x80 || (b2 & 0xc0) !== 0x80) throw new DocumentError('Invalid UTF-8 sequence in SVG.');
      const code = ((b0 & 0x0f) << 12) | ((b1 & 0x3f) << 6) | (b2 & 0x3f);
      if (code < 0x800 || (code >= 0xd800 && code <= 0xdfff)) throw new DocumentError('Invalid UTF-8 code point in SVG.');
      chunks.push(String.fromCharCode(code));
    } else if ((b0 & 0xf8) === 0xf0) {
      if (i + 2 >= bytes.length) throw new DocumentError('Truncated UTF-8 sequence in SVG.');
      const b1 = bytes[i++]!;
      const b2 = bytes[i++]!;
      const b3 = bytes[i++]!;
      if ((b1 & 0xc0) !== 0x80 || (b2 & 0xc0) !== 0x80 || (b3 & 0xc0) !== 0x80) {
        throw new DocumentError('Invalid UTF-8 sequence in SVG.');
      }
      const code = ((b0 & 0x07) << 18) | ((b1 & 0x3f) << 12) | ((b2 & 0x3f) << 6) | (b3 & 0x3f);
      if (code < 0x10000 || code > 0x10ffff) throw new DocumentError('Invalid UTF-8 code point in SVG.');
      const adjusted = code - 0x10000;
      chunks.push(String.fromCharCode(0xd800 + (adjusted >>> 10), 0xdc00 + (adjusted & 0x3ff)));
    } else {
      throw new DocumentError('Invalid UTF-8 byte in SVG.');
    }
  }
  return chunks.join('');
}

function readUint16BE(bytes: Uint8Array, offset: number): number {
  return (bytes[offset]! << 8) | bytes[offset + 1]!;
}

function readUint32BE(bytes: Uint8Array, offset: number): number {
  return ((bytes[offset]! * 0x1000000) + (bytes[offset + 1]! << 16) + (bytes[offset + 2]! << 8) + bytes[offset + 3]!) >>> 0;
}

function readUint24LE(bytes: Uint8Array, offset: number): number {
  return bytes[offset]! | (bytes[offset + 1]! << 8) | (bytes[offset + 2]! << 16);
}

function readUint32LE(bytes: Uint8Array, offset: number): number {
  return (bytes[offset]! | (bytes[offset + 1]! << 8) | (bytes[offset + 2]! << 16) | (bytes[offset + 3]! * 0x1000000)) >>> 0;
}

function checkImageDimensions(width: number, height: number): void {
  if (
    !Number.isInteger(width) ||
    !Number.isInteger(height) ||
    width < 1 ||
    height < 1 ||
    width > mediaLimits.maxDimension ||
    height > mediaLimits.maxDimension ||
    width * height > mediaLimits.maxPixels
  ) {
    throw new DocumentError('Image dimensions exceed supported limits.');
  }
}

const pngSignature = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);

function inspectPngBytes(bytes: Uint8Array): { readonly width: number; readonly height: number } {
  if (bytes.length < 33 || !pngSignature.every((b, idx) => bytes[idx] === b)) {
    throw new DocumentError('Invalid PNG image header.');
  }
  let offset = pngSignature.length;
  let width = 0;
  let height = 0;
  let sawIhdr = false;
  let sawIend = false;
  while (offset < bytes.length) {
    if (bytes.length - offset < 12) throw new DocumentError('Truncated PNG chunk.');
    const length = readUint32BE(bytes, offset);
    if (length > bytes.length - offset - 12) throw new DocumentError('Invalid PNG chunk length.');
    const type = String.fromCharCode(bytes[offset + 4]!, bytes[offset + 5]!, bytes[offset + 6]!, bytes[offset + 7]!);
    if (!sawIhdr && type !== 'IHDR') throw new DocumentError('PNG missing IHDR header.');
    if (type === 'IHDR') {
      if (sawIhdr || length !== 13) throw new DocumentError('Invalid PNG IHDR chunk.');
      width = readUint32BE(bytes, offset + 8);
      height = readUint32BE(bytes, offset + 12);
      sawIhdr = true;
    } else if (type === 'IEND') {
      if (length !== 0 || offset + 12 !== bytes.length) throw new DocumentError('Invalid PNG IEND chunk.');
      sawIend = true;
    }
    offset += 12 + length;
  }
  if (!sawIhdr || !sawIend) throw new DocumentError('Incomplete PNG image.');
  checkImageDimensions(width, height);
  return { width, height };
}

function inspectJpegBytes(bytes: Uint8Array): { readonly width: number; readonly height: number } {
  if (bytes.length < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) {
    throw new DocumentError('Invalid JPEG image header.');
  }
  let offset = 2;
  while (offset + 3 < bytes.length) {
    if (bytes[offset] !== 0xff) {
      offset += 1;
      continue;
    }
    while (offset < bytes.length && bytes[offset] === 0xff) offset += 1;
    if (offset >= bytes.length) break;
    const marker = bytes[offset++]!;
    if (marker === 0x00 || (marker >= 0xd0 && marker <= 0xd9)) continue;
    if (offset + 1 >= bytes.length) break;
    const segmentLength = readUint16BE(bytes, offset);
    if (segmentLength < 2 || offset + segmentLength > bytes.length) {
      throw new DocumentError('Truncated JPEG segment.');
    }
    if (
      marker === 0xc0 || marker === 0xc1 || marker === 0xc2 || marker === 0xc3 ||
      marker === 0xc5 || marker === 0xc6 || marker === 0xc7 ||
      marker === 0xc9 || marker === 0xca || marker === 0xcb ||
      marker === 0xcd || marker === 0xce || marker === 0xcf
    ) {
      if (segmentLength < 7) throw new DocumentError('Invalid JPEG SOF segment.');
      const height = readUint16BE(bytes, offset + 3);
      const width = readUint16BE(bytes, offset + 5);
      checkImageDimensions(width, height);
      return { width, height };
    }
    offset += segmentLength;
  }
  throw new DocumentError('JPEG image dimensions could not be determined.');
}

function inspectWebpBytes(bytes: Uint8Array): { readonly width: number; readonly height: number } {
  if (
    bytes.length < 21 ||
    bytes[0] !== 0x52 || bytes[1] !== 0x49 || bytes[2] !== 0x46 || bytes[3] !== 0x46 ||
    bytes[8] !== 0x57 || bytes[9] !== 0x45 || bytes[10] !== 0x42 || bytes[11] !== 0x50
  ) {
    throw new DocumentError('Invalid WebP image header.');
  }
  const chunkId = String.fromCharCode(bytes[12]!, bytes[13]!, bytes[14]!, bytes[15]!);
  if (chunkId === 'VP8X') {
    if (bytes.length < 30) throw new DocumentError('Truncated WebP VP8X chunk.');
    const width = readUint24LE(bytes, 24) + 1;
    const height = readUint24LE(bytes, 27) + 1;
    checkImageDimensions(width, height);
    return { width, height };
  }
  if (chunkId === 'VP8L') {
    if (bytes.length < 25 || bytes[20] !== 0x2f) throw new DocumentError('Invalid WebP VP8L chunk.');
    const bits = readUint32LE(bytes, 21);
    const width = (bits & 0x3fff) + 1;
    const height = ((bits >>> 14) & 0x3fff) + 1;
    checkImageDimensions(width, height);
    return { width, height };
  }
  if (chunkId === 'VP8 ') {
    if (bytes.length < 30 || bytes[23] !== 0x9d || bytes[24] !== 0x01 || bytes[25] !== 0x2a) {
      throw new DocumentError('Invalid WebP VP8 chunk.');
    }
    const width = (bytes[26]! | ((bytes[27]! & 0x3f) << 8));
    const height = (bytes[28]! | ((bytes[29]! & 0x3f) << 8));
    checkImageDimensions(width, height);
    return { width, height };
  }
  throw new DocumentError('Unsupported WebP chunk layout.');
}

function parseSvgLength(raw: string | undefined): number | undefined {
  if (!raw) return undefined;
  const match = /^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*(px|pt|pc|in|cm|mm)?\s*$/iu.exec(raw);
  if (!match) return undefined;
  const value = Number(match[1]);
  if (!Number.isFinite(value) || value <= 0) return undefined;
  const unit = (match[2] ?? 'px').toLowerCase();
  const px = unit === 'pt' ? value * (96 / 72)
    : unit === 'pc' ? value * 16
    : unit === 'in' ? value * 96
    : unit === 'cm' ? value * (96 / 2.54)
    : unit === 'mm' ? value * (96 / 25.4)
    : value;
  return Math.max(1, Math.min(mediaLimits.maxDimension, Math.round(px)));
}

export function sanitizeSvgText(svgText: string): {
  readonly sanitized: string;
  readonly width: number;
  readonly height: number;
} {
  if (typeof svgText !== 'string' || svgText.includes('\0')) {
    throw new DocumentError('Invalid SVG document.');
  }
  const trimmed = svgText.replace(/^\uFEFF/u, '').trim();
  if (/<!(?:DOCTYPE|ENTITY)\b/iu.test(trimmed)) {
    throw new DocumentError('SVG DTD declarations are not allowed.');
  }
  if (!/<svg\b[^>]*>/iu.test(trimmed) || !/<\/svg\s*>/iu.test(trimmed)) {
    throw new DocumentError('Missing <svg> root element.');
  }

  let sanitized = trimmed
    .replace(/<script\b[\s\S]*?<\/script\s*>/giu, '')
    .replace(/<script\b[^>]*\/\s*>/giu, '')
    .replace(/<foreignObject\b[\s\S]*?<\/foreignObject\s*>/giu, '')
    .replace(/<foreignObject\b[^>]*\/\s*>/giu, '')
    .replace(/<iframe\b[\s\S]*?<\/iframe\s*>/giu, '')
    .replace(/<iframe\b[^>]*\/\s*>/giu, '')
    .replace(/<object\b[\s\S]*?<\/object\s*>/giu, '')
    .replace(/<object\b[^>]*\/\s*>/giu, '')
    .replace(/<embed\b[\s\S]*?<\/embed\s*>/giu, '')
    .replace(/<embed\b[^>]*\/\s*>/giu, '')
    .replace(/<link\b[^>]*>/giu, '')
    .replace(/<meta\b[^>]*>/giu, '');

  // Remove inline event handler attributes (onload=, onclick=, etc.)
  sanitized = sanitized.replace(/\s+on[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/giu, '');

  // Strip dangerous URI schemes and external http/https href/xlink:href/src attributes
  sanitized = sanitized.replace(
    /\s+(?:xlink:href|href|src)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))/giu,
    (full, dq: string | undefined, sq: string | undefined, uq: string | undefined) => {
      const value = (dq ?? sq ?? uq ?? '').trim();
      if (/^(?:javascript|vbscript|data\s*:\s*text\/html|https?|file|ftp):/iu.test(value) || value.startsWith('//')) {
        return '';
      }
      return full;
    },
  );

  // Strip dangerous schemes inside style attributes / CSS url(...)
  sanitized = sanitized.replace(
    /url\(\s*(?:"([^"]*)"|'([^']*)'|([^)]*))\s*\)/giu,
    (full, dq: string | undefined, sq: string | undefined, uq: string | undefined) => {
      const target = (dq ?? sq ?? uq ?? '').trim();
      if (/^(?:javascript|vbscript|data\s*:\s*text\/html|https?|file|ftp):/iu.test(target) || target.startsWith('//')) {
        return 'none';
      }
      return full;
    },
  );
  sanitized = sanitized.replace(/(?:javascript|vbscript)\s*:/giu, '');

  const openTagMatch = /<svg\b([^>]*)>/iu.exec(sanitized);
  if (!openTagMatch) {
    throw new DocumentError('Invalid <svg> root element.');
  }
  const attrs = openTagMatch[1] ?? '';
  const widthAttr = /\bwidth\s*=\s*(?:"([^"]*)"|'([^']*)')/iu.exec(attrs);
  const heightAttr = /\bheight\s*=\s*(?:"([^"]*)"|'([^']*)')/iu.exec(attrs);
  const viewBoxAttr = /\bviewBox\s*=\s*(?:"([^"]*)"|'([^']*)')/iu.exec(attrs);

  let width = parseSvgLength(widthAttr?.[1] ?? widthAttr?.[2]);
  let height = parseSvgLength(heightAttr?.[1] ?? heightAttr?.[2]);

  if ((width === undefined || height === undefined) && viewBoxAttr) {
    const parts = (viewBoxAttr[1] ?? viewBoxAttr[2] ?? '').trim().split(/[\s,]+/u).map(Number);
    if (parts.length === 4 && Number.isFinite(parts[2]) && Number.isFinite(parts[3]) && parts[2]! > 0 && parts[3]! > 0) {
      width = width ?? Math.max(1, Math.min(mediaLimits.maxDimension, Math.round(parts[2]!)));
      height = height ?? Math.max(1, Math.min(mediaLimits.maxDimension, Math.round(parts[3]!)));
    }
  }

  width = width ?? 300;
  height = height ?? 150;
  checkImageDimensions(width, height);
  return { sanitized, width, height };
}

export function inspectMediaBytes(
  mimeType: MediaMimeType,
  bytes: Uint8Array,
): { readonly width: number; readonly height: number; readonly sanitizedBytes?: Uint8Array } {
  if (!(bytes instanceof Uint8Array) || bytes.length === 0) {
    throw new DocumentError('Empty media payload.');
  }
  if (mimeType === 'image/svg+xml') {
    if (bytes.length > mediaLimits.maxSvgBytes) {
      throw new DocumentError('SVG payload exceeds 4 MiB limit.');
    }
    const text = decodeUtf8Bytes(bytes);
    const { sanitized, width, height } = sanitizeSvgText(text);
    const sanitizedBytes = encodeUtf8Bytes(sanitized);
    return { width, height, sanitizedBytes };
  }
  if (bytes.length > mediaLimits.maxBytes) {
    throw new DocumentError('Media payload exceeds 16 MiB limit.');
  }
  if (mimeType === 'image/png') return inspectPngBytes(bytes);
  if (mimeType === 'image/jpeg') return inspectJpegBytes(bytes);
  if (mimeType === 'image/webp') return inspectWebpBytes(bytes);
  throw new DocumentError('Unsupported media MIME type.');
}

/**
 * Adjusts a drawing placement when rows or columns are inserted (`delta > 0`) or deleted (`delta < 0`)
 * starting at 1-based `index`. `freeFloating` placements do not shift; `moveOnly` and `moveAndSize`
 * shift their anchor coordinate while clamping to valid worksheet bounds.
 */
export function adjustDrawingPlacementForAxisEdit(
  placement: DrawingPlacement,
  axis: 'row' | 'column',
  index: number,
  delta: number,
  _defaultTrackSize = 26,
): DrawingPlacement {
  if (delta === 0 || placement.mode === 'freeFloating') return placement;
  const maxAxis = axis === 'row' ? documentLimits.rows : documentLimits.columns;
  const current = placement[axis];
  if (delta > 0) {
    if (current < index) return placement;
    const next = Math.min(maxAxis, current + delta);
    return next === current ? placement : { ...placement, [axis]: next };
  }
  const removeCount = -delta;
  const removeEnd = index + removeCount - 1;
  if (current < index) return placement;
  const next = current <= removeEnd
    ? Math.max(1, Math.min(maxAxis, index))
    : Math.max(1, current - removeCount);
  return next === current ? placement : { ...placement, [axis]: next };
}

