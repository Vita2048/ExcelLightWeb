import type { Element } from '@xmldom/xmldom';
import {
  inkLimits,
  inkStrokeBounds,
  isValidInkEffect,
  type InkBounds,
  type InkEffect,
  type InkPoint,
  type InkStroke,
  type InkTool,
} from '../../core/ink';
import type { IdFactory, WorkbookDocument } from '../../core/workbook';
import {
  attr,
  childElements,
  descendantElements,
  escapeAttribute,
  firstChild,
  parseXmlPart,
  relationshipNamespace,
  textOf,
} from './xlsx-xml';

export const inkContentType = 'application/inkml+xml';
export const customXmlRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml';
export const inkMlNamespace = 'http://www.w3.org/2003/InkML';
export const mcNamespace = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
export const xdr14Namespace = 'http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing';

const emuPerPx = 9525;
const pxPerCm = 96 / 2.54;
const himetricPerPx = 2540 / 96; // 1000 units/cm = himetric

export interface InkMlImportMeta {
  readonly name?: string;
  readonly altText?: string;
  readonly hidden?: boolean;
  readonly zIndex: number;
  readonly remainingStrokes: number;
  readonly remainingPoints: number;
}

interface TraceFormatInfo {
  readonly xIndex: number;
  readonly yIndex: number;
  readonly fIndex: number;
  readonly channelCount: number;
  readonly xResPerCm: number;
  readonly yResPerCm: number;
  readonly fMax?: number;
}

interface BrushInfo {
  readonly tool: InkTool;
  readonly colorRgb: string;
  readonly effect?: InkEffect;
  readonly widthPx: number;
  readonly opacity: number;
  readonly ignorePressure: boolean;
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value));
}

function round2(value: number): number {
  return Math.round(value * 100) / 100;
}

function normalizeHexColor(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const cleaned = raw.trim().replace(/^#/u, '').toUpperCase();
  if (/^[0-9A-F]{6}$/u.test(cleaned)) return cleaned;
  if (/^[0-9A-F]{8}$/u.test(cleaned)) return cleaned.slice(2);
  if (/^[0-9A-F]{3}$/u.test(cleaned)) {
    return cleaned.split('').map(c => c + c).join('');
  }
  return undefined;
}

function unitLengthToPx(value: number, units: string | undefined): number {
  if (!Number.isFinite(value) || value <= 0) return 0;
  const u = (units ?? 'cm').trim().toLowerCase();
  if (u === 'cm') return value * pxPerCm;
  if (u === 'mm') return value * (pxPerCm / 10);
  if (u === 'in') return value * 96;
  if (u === 'pt') return value * (96 / 72);
  if (u === 'px') return value;
  if (u === 'dev') return value;
  return value * pxPerCm;
}

function resolutionToPerCm(value: number, units: string | undefined): number {
  if (!Number.isFinite(value) || value <= 0) return 1000;
  const u = (units ?? '1/cm').trim().toLowerCase();
  if (u === '1/cm') return value;
  if (u === '1/mm') return value * 10;
  if (u === '1/in') return value / 2.54;
  return value;
}

function stripRefPrefix(ref: string | undefined): string | undefined {
  if (!ref) return undefined;
  return ref.trim().replace(/^#/u, '') || undefined;
}

function xmlIdOf(el: Element): string | undefined {
  return (
    el.getAttribute('xml:id') ||
    el.getAttributeNS('http://www.w3.org/XML/1998/namespace', 'id') ||
    attr(el, 'id') ||
    undefined
  );
}

/**
 * Decodes W3C InkML trace data supporting sticky explicit (`!`), 1st-order delta (`'`),
 * and 2nd-order delta (`"`) prefix operators, plus compact negative/quote transitions
 * without intervening spaces (as emitted by Excel, e.g. `3515 93,'0'-93,"-1"117,-2 1,-1-1`).
 */
export function decodeInkMlTrace(traceText: string, channelCount: number): number[][] {
  if (channelCount < 2) return [];
  const trimmed = traceText.trim();
  if (!trimmed) return [];

  const samples: number[][] = [];
  const ops = new Array<string>(channelCount).fill('!');
  const prev = new Array<number>(channelCount).fill(0);
  const vel = new Array<number>(channelCount).fill(0);
  const tokenPattern = /([!'"])?([+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?|\?)/gu;

  const rawSamples = trimmed.split(',');
  for (const rawSample of rawSamples) {
    tokenPattern.lastIndex = 0;
    const values: string[] = [];
    const sampleOps: (string | undefined)[] = [];
    let match: RegExpExecArray | null;
    while ((match = tokenPattern.exec(rawSample)) !== null) {
      sampleOps.push(match[1]);
      values.push(match[2]!);
    }
    if (values.length === 0) continue;

    const current = new Array<number>(channelCount);
    let valid = true;
    for (let ch = 0; ch < channelCount; ch++) {
      if (ch < values.length) {
        if (sampleOps[ch] !== undefined) {
          ops[ch] = sampleOps[ch]!;
        }
        const raw = values[ch]!;
        if (raw === '?') {
          current[ch] = prev[ch]!;
          continue;
        }
        const num = Number(raw);
        if (!Number.isFinite(num)) {
          valid = false;
          break;
        }
        const op = ops[ch]!;
        if (op === '!') {
          vel[ch] = num - prev[ch]!;
          current[ch] = num;
        } else if (op === "'") {
          vel[ch] = num;
          current[ch] = prev[ch]! + num;
        } else {
          // Second-order delta (")
          vel[ch] = vel[ch]! + num;
          current[ch] = prev[ch]! + vel[ch]!;
        }
        prev[ch] = current[ch]!;
      } else {
        current[ch] = prev[ch]!;
      }
    }
    if (valid) samples.push(current);
  }

  return samples;
}

function readTraceFormatFromContext(contextEl: Element | undefined): TraceFormatInfo {
  const defaultFormat: TraceFormatInfo = {
    xIndex: 0,
    yIndex: 1,
    fIndex: -1,
    channelCount: 2,
    xResPerCm: 1000,
    yResPerCm: 1000,
  };
  if (!contextEl) return defaultFormat;

  const inkSource = firstChild(contextEl, 'inkSource');
  if (!inkSource) return defaultFormat;

  const traceFormat = firstChild(inkSource, 'traceFormat');
  const channels = traceFormat ? childElements(traceFormat, 'channel') : [];
  let xIndex = -1;
  let yIndex = -1;
  let fIndex = -1;
  let fMax: number | undefined;
  channels.forEach((ch, idx) => {
    const name = (attr(ch, 'name') ?? '').toUpperCase();
    if (name === 'X') xIndex = idx;
    else if (name === 'Y') yIndex = idx;
    else if (name === 'F') {
      fIndex = idx;
      const maxAttr = Number(attr(ch, 'max') ?? '');
      if (Number.isFinite(maxAttr) && maxAttr > 0) fMax = maxAttr;
    }
  });
  if (xIndex < 0) xIndex = 0;
  if (yIndex < 0) yIndex = 1;

  let xResPerCm = 1000;
  let yResPerCm = 1000;
  const chProps = firstChild(inkSource, 'channelProperties');
  for (const prop of childElements(chProps, 'channelProperty')) {
    const name = (attr(prop, 'name') ?? '').toLowerCase();
    if (name !== 'resolution') continue;
    const val = Number(attr(prop, 'value') ?? '');
    if (!Number.isFinite(val) || val <= 0) continue;
    const res = resolutionToPerCm(val, attr(prop, 'units'));
    const channel = (attr(prop, 'channel') ?? '').toUpperCase();
    if (channel === 'X') xResPerCm = res;
    else if (channel === 'Y') yResPerCm = res;
  }

  return {
    xIndex,
    yIndex,
    fIndex,
    channelCount: Math.max(2, channels.length),
    xResPerCm,
    yResPerCm,
    ...(fMax !== undefined ? { fMax } : {}),
  };
}

function readBrush(brushEl: Element | undefined): BrushInfo {
  const defaultBrush: BrushInfo = {
    tool: 'pen',
    colorRgb: '000000',
    widthPx: 2,
    opacity: 1,
    ignorePressure: false,
  };
  if (!brushEl) return defaultBrush;

  let widthPx = 0;
  let heightPx = 0;
  let colorRgb: string | undefined;
  let tip = '';
  let rasterOp = '';
  let inkEffects = '';
  let transparency: number | undefined;
  let ignorePressure = false;

  for (const prop of childElements(brushEl, 'brushProperty')) {
    const name = (attr(prop, 'name') ?? '').toLowerCase();
    const rawVal = attr(prop, 'value');
    const units = attr(prop, 'units');
    if (name === 'width' && rawVal !== undefined) {
      widthPx = unitLengthToPx(Number(rawVal), units);
    } else if (name === 'height' && rawVal !== undefined) {
      heightPx = unitLengthToPx(Number(rawVal), units);
    } else if (name === 'color') {
      colorRgb = normalizeHexColor(rawVal);
    } else if (name === 'tip') {
      tip = (rawVal ?? '').trim().toLowerCase();
    } else if (name === 'rasterop') {
      rasterOp = (rawVal ?? '').trim().toLowerCase();
    } else if (name === 'inkeffects') {
      inkEffects = (rawVal ?? '').trim().toLowerCase();
    } else if (name === 'transparency' && rawVal !== undefined) {
      const t = Number(rawVal);
      if (Number.isFinite(t)) transparency = clamp(t, 0, 1);
    } else if (name === 'ignorepressure') {
      ignorePressure = rawVal === '1' || rawVal?.toLowerCase() === 'true';
    }
  }

  const isPencil = inkEffects === 'pencil';
  const isHighlighter = !isPencil && (rasterOp === 'maskpen' || tip === 'rectangle');
  const tool: InkTool = isHighlighter ? 'highlighter' : isPencil ? 'pencil' : 'pen';
  const rawEffect = inkEffects === 'bronze' ? 'gold' : inkEffects;
  const effect: InkEffect | undefined = rawEffect && isValidInkEffect(rawEffect) && rawEffect !== 'solid'
    ? rawEffect
    : undefined;
  // Pencil/pen use brush width directly (Excel emits e.g. width=0.05cm, height=0.3cm for pencil);
  // highlighters use the chisel tip's max dimension.
  const rawWidthPx = isHighlighter
    ? Math.max(widthPx, heightPx)
    : (widthPx > 0 ? widthPx : heightPx);
  const resolvedWidth = rawWidthPx > 0
    ? clamp(round2(rawWidthPx), inkLimits.minWidth, inkLimits.maxWidth)
    : isHighlighter ? 16 : 2;
  const opacity = transparency !== undefined
    ? clamp(round2(1 - transparency), inkLimits.minOpacity, inkLimits.maxOpacity)
    : isHighlighter ? 0.45 : isPencil ? 0.78 : 1;

  return {
    tool,
    colorRgb: colorRgb ?? '000000',
    ...(effect ? { effect } : {}),
    widthPx: resolvedWidth,
    opacity,
    ignorePressure,
  };
}

function downsamplePoints(points: readonly InkPoint[], maxPoints: number): readonly InkPoint[] {
  if (points.length <= maxPoints || maxPoints < 2) return points;
  const out: InkPoint[] = [];
  const step = (points.length - 1) / (maxPoints - 1);
  for (let i = 0; i < maxPoints; i++) {
    const idx = i === maxPoints - 1 ? points.length - 1 : Math.round(i * step);
    out.push(points[idx]!);
  }
  return out;
}

export function parseInkMlPart(
  bytes: Uint8Array,
  rect: InkBounds,
  meta: InkMlImportMeta,
  makeId: IdFactory,
): readonly InkStroke[] | undefined {
  if (meta.remainingStrokes <= 0 || meta.remainingPoints <= 0) return undefined;

  let root: Element;
  try {
    root = parseXmlPart(bytes, 'InkML part').root;
  } catch {
    return undefined;
  }
  if (root.localName !== 'ink') return undefined;

  const contexts = new Map<string, TraceFormatInfo>();
  const brushes = new Map<string, BrushInfo>();
  let defaultContext: TraceFormatInfo | undefined;
  let defaultBrush: BrushInfo | undefined;

  for (const defs of childElements(root, 'definitions')) {
    for (const ctxEl of childElements(defs, 'context')) {
      const info = readTraceFormatFromContext(ctxEl);
      const id = xmlIdOf(ctxEl);
      if (id) contexts.set(id, info);
      if (!defaultContext) defaultContext = info;
    }
    for (const brushEl of childElements(defs, 'brush')) {
      const info = readBrush(brushEl);
      const id = xmlIdOf(brushEl);
      if (id) brushes.set(id, info);
      if (!defaultBrush) defaultBrush = info;
    }
  }

  const traceEls = descendantElements(root, 'trace');
  if (traceEls.length === 0) return undefined;

  interface RawTrace {
    readonly samples: number[][];
    readonly format: TraceFormatInfo;
    readonly brush: BrushInfo;
  }

  const rawTraces: RawTrace[] = [];
  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;

  for (const traceEl of traceEls) {
    if (rawTraces.length >= meta.remainingStrokes) break;
    const ctxRef = stripRefPrefix(attr(traceEl, 'contextRef'));
    const brushRef = stripRefPrefix(attr(traceEl, 'brushRef'));
    const format = (ctxRef ? contexts.get(ctxRef) : undefined) ?? defaultContext ?? readTraceFormatFromContext(undefined);
    const brush = (brushRef ? brushes.get(brushRef) : undefined) ?? defaultBrush ?? readBrush(undefined);
    const samples = decodeInkMlTrace(textOf(traceEl) ?? '', format.channelCount);
    if (samples.length === 0) continue;

    for (const sample of samples) {
      const sx = sample[format.xIndex]!;
      const sy = sample[format.yIndex]!;
      if (sx < minX) minX = sx;
      if (sy < minY) minY = sy;
      if (sx > maxX) maxX = sx;
      if (sy > maxY) maxY = sy;
    }
    rawTraces.push({ samples, format, brush });
  }

  if (rawTraces.length === 0 || !Number.isFinite(minX) || !Number.isFinite(minY)) return undefined;

  const rawW = Math.max(0, maxX - minX);
  const rawH = Math.max(0, maxY - minY);
  const maxHalfPad = Math.max(4, Math.max(...rawTraces.map(t => t.brush.widthPx)) / 2);
  const padX = Math.min(maxHalfPad, Math.max(0, rect.width / 4));
  const padY = Math.min(maxHalfPad, Math.max(0, rect.height / 4));
  const targetX = rect.x + padX;
  const targetY = rect.y + padY;
  const targetW = Math.max(0, rect.width - padX * 2);
  const targetH = Math.max(0, rect.height - padY * 2);

  const scaleX = rawW > 0 ? targetW / rawW : 0;
  const scaleY = rawH > 0 ? targetH / rawH : 0;

  let remainingPoints = meta.remainingPoints;
  const groupId = rawTraces.length >= 2 ? makeId() : undefined;
  const strokes: InkStroke[] = [];

  for (let i = 0; i < rawTraces.length; i++) {
    const trace = rawTraces[i]!;
    if (remainingPoints <= 0) break;

    const mapped: InkPoint[] = trace.samples.map(sample => {
      const sx = sample[trace.format.xIndex]!;
      const sy = sample[trace.format.yIndex]!;
      const px = rawW > 0 ? targetX + (sx - minX) * scaleX : rect.x + rect.width / 2;
      const py = rawH > 0 ? targetY + (sy - minY) * scaleY : rect.y + rect.height / 2;
      let pressure: number | undefined;
      if (!trace.brush.ignorePressure && trace.format.fIndex >= 0 && trace.format.fMax) {
        const rawF = sample[trace.format.fIndex];
        if (rawF !== undefined && Number.isFinite(rawF)) {
          pressure = clamp(round2(rawF / trace.format.fMax), 0, 1);
        }
      }
      return {
        x: clamp(round2(px), 0, inkLimits.maxCoordinate),
        y: clamp(round2(py), 0, inkLimits.maxCoordinate),
        ...(pressure !== undefined ? { pressure } : {}),
      };
    });

    const maxAllowed = Math.min(inkLimits.maxPointsPerStroke, remainingPoints);
    const finalPoints = downsamplePoints(mapped, maxAllowed);
    if (finalPoints.length === 0) continue;
    remainingPoints -= finalPoints.length;

    const baseName = meta.name?.replace(/\0/gu, '').trim().slice(0, inkLimits.maxNameLength);
    const name = baseName
      ? (rawTraces.length > 1 ? `${baseName} ${i + 1}`.slice(0, inkLimits.maxNameLength) : baseName)
      : undefined;
    const altText = meta.altText?.replace(/\0/gu, '').trim().slice(0, inkLimits.maxAltTextLength);

    strokes.push({
      id: makeId(),
      ...(name ? { name } : {}),
      tool: trace.brush.tool,
      colorRgb: trace.brush.colorRgb,
      ...(trace.brush.effect ? { effect: trace.brush.effect } : {}),
      width: trace.brush.widthPx,
      opacity: trace.brush.opacity,
      points: finalPoints,
      zIndex: meta.zIndex,
      ...(groupId ? { groupId } : {}),
      ...(meta.hidden ? { hidden: true } : {}),
      ...(altText ? { altText } : {}),
    });
  }

  return strokes.length > 0 ? strokes : undefined;
}

export function hasApproximateInkExport(document: WorkbookDocument): boolean {
  return document.sheets.some(sheet =>
    (sheet.inkStrokes ?? []).some(
      stroke =>
        (stroke.effect !== undefined && stroke.effect !== 'solid') ||
        stroke.tool === 'pencil' ||
        (stroke.dash !== undefined && stroke.dash !== 'solid'),
    ),
  );
}

export function buildInkMlXml(stroke: InkStroke): string {
  const bounds = inkStrokeBounds(stroke);
  const isHighlighter = stroke.tool === 'highlighter';
  const sizeCm = round2(stroke.width / pxPerCm);
  const widthCm = isHighlighter ? round2(Math.max(0.05, sizeCm * 0.5)) : Math.max(0.01, sizeCm);
  const heightCm = Math.max(0.05, sizeCm);
  const tip = isHighlighter ? 'rectangle' : 'ellipse';
  const rasterOp = isHighlighter ? 'maskPen' : 'copyPen';
  const transparency = clamp(Math.round((1 - stroke.opacity) * 1000) / 1000, 0, 1);

  const traceCoords = stroke.points
    .map(pt => {
      const hx = Math.round((pt.x - bounds.x) * himetricPerPx);
      const hy = Math.round((pt.y - bounds.y) * himetricPerPx);
      return `${hx} ${hy}`;
    })
    .join(',');

  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<inkml:ink xmlns:inkml="${inkMlNamespace}">` +
    '<inkml:definitions>' +
    '<inkml:context xml:id="ctx0">' +
    '<inkml:inkSource xml:id="inkSrc0">' +
    '<inkml:traceFormat>' +
    '<inkml:channel name="X" type="integer" min="-2.14748E9" max="2.14748E9" units="cm"/>' +
    '<inkml:channel name="Y" type="integer" min="-2.14748E9" max="2.14748E9" units="cm"/>' +
    '</inkml:traceFormat>' +
    '<inkml:channelProperties>' +
    '<inkml:channelProperty channel="X" name="resolution" value="1000" units="1/cm"/>' +
    '<inkml:channelProperty channel="Y" name="resolution" value="1000" units="1/cm"/>' +
    '</inkml:channelProperties>' +
    '</inkml:inkSource>' +
    '</inkml:context>' +
    '<inkml:brush xml:id="br0">' +
    `<inkml:brushProperty name="width" value="${widthCm}" units="cm"/>` +
    `<inkml:brushProperty name="height" value="${heightCm}" units="cm"/>` +
    `<inkml:brushProperty name="color" value="#${escapeAttribute(stroke.colorRgb.toUpperCase())}"/>` +
    `<inkml:brushProperty name="tip" value="${tip}"/>` +
    `<inkml:brushProperty name="rasterOp" value="${rasterOp}"/>` +
    (transparency > 0 ? `<inkml:brushProperty name="transparency" value="${transparency}"/>` : '') +
    '<inkml:brushProperty name="ignorePressure" value="1"/>' +
    '</inkml:brush>' +
    '</inkml:definitions>' +
    `<inkml:trace contextRef="#ctx0" brushRef="#br0">${traceCoords}</inkml:trace>` +
    '</inkml:ink>';
}

export function buildInkContentPartXml(
  rId: string,
  shapeId: number,
  stroke: InkStroke,
  bounds: InkBounds,
): string {
  const name = escapeAttribute(stroke.name ?? `Ink ${shapeId}`);
  const descrAttr = stroke.altText ? ` descr="${escapeAttribute(stroke.altText)}"` : '';
  const hiddenAttr = stroke.hidden ? ' hidden="1"' : '';
  const ox = Math.round(bounds.x * emuPerPx);
  const oy = Math.round(bounds.y * emuPerPx);
  const cx = Math.max(1, Math.round(bounds.width * emuPerPx));
  const cy = Math.max(1, Math.round(bounds.height * emuPerPx));

  return `<mc:AlternateContent xmlns:mc="${mcNamespace}" xmlns:xdr14="${xdr14Namespace}">` +
    '<mc:Choice Requires="xdr14">' +
    `<xdr:contentPart xmlns:r="${relationshipNamespace}" r:id="${escapeAttribute(rId)}">` +
    '<xdr14:nvContentPartPr>' +
    `<xdr14:cNvPr id="${shapeId}" name="${name}"${descrAttr}${hiddenAttr}/>` +
    '<xdr14:cNvContentPartPr/>' +
    '</xdr14:nvContentPartPr>' +
    '<xdr14:nvPr macro=""/>' +
    `<xdr14:xfrm><a:off x="${ox}" y="${oy}"/><a:ext cx="${cx}" cy="${cy}"/></xdr14:xfrm>` +
    '</xdr:contentPart>' +
    '</mc:Choice>' +
    '</mc:AlternateContent>';
}
