import type { DrawingLineDash } from './drawing';
import type { DocumentId } from './workbook';

export const inkLimits = Object.freeze({
  maxStrokesPerSheet: 500,
  maxPointsPerStroke: 4000,
  maxTotalPointsPerSheet: 100_000,
  minWidth: 0.5,
  maxWidth: 48,
  minOpacity: 0.05,
  maxOpacity: 1,
  maxNameLength: 120,
  maxAltTextLength: 2000,
  maxCoordinate: 1_000_000_000,
});

export const inkTools = ['pen', 'pencil', 'highlighter'] as const;
export type InkTool = (typeof inkTools)[number];

export const inkEffects = ['solid', 'galaxy', 'rainbow', 'gold', 'silver'] as const;
export type InkEffect = (typeof inkEffects)[number];

export interface InkPoint {
  readonly x: number;
  readonly y: number;
  readonly pressure?: number;
}

export interface InkStroke {
  readonly id: DocumentId;
  readonly name?: string;
  readonly tool: InkTool;
  readonly colorRgb: string;
  readonly effect?: InkEffect;
  readonly width: number;
  readonly opacity: number;
  readonly dash?: DrawingLineDash;
  readonly points: readonly InkPoint[];
  readonly zIndex?: number;
  readonly rotation?: number;
  readonly groupId?: DocumentId;
  readonly hidden?: boolean;
  readonly lockAspectRatio?: boolean;
  readonly altText?: string;
  readonly decorative?: boolean;
}

export interface InkBounds {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

export function isValidInkTool(value: unknown): value is InkTool {
  return typeof value === 'string' && (inkTools as readonly string[]).includes(value);
}

export function isValidInkEffect(value: unknown): value is InkEffect {
  return typeof value === 'string' && (inkEffects as readonly string[]).includes(value);
}

function rawPointsBounds(points: readonly InkPoint[]): { minX: number; minY: number; maxX: number; maxY: number } {
  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;
  for (const pt of points) {
    if (pt.x < minX) minX = pt.x;
    if (pt.y < minY) minY = pt.y;
    if (pt.x > maxX) maxX = pt.x;
    if (pt.y > maxY) maxY = pt.y;
  }
  return { minX, minY, maxX, maxY };
}

export function inkStrokeBounds(stroke: InkStroke): InkBounds {
  const { minX, minY, maxX, maxY } = rawPointsBounds(stroke.points);
  const pad = Math.max(4, stroke.width / 2);
  const x = Math.max(0, minX - pad);
  const y = Math.max(0, minY - pad);
  const right = maxX + pad;
  const bottom = maxY + pad;
  return {
    x,
    y,
    width: Math.max(8, right - x),
    height: Math.max(8, bottom - y),
  };
}

export function inkSelectionBounds(strokes: readonly InkStroke[]): InkBounds | undefined {
  if (strokes.length === 0) return undefined;
  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxRight = Number.NEGATIVE_INFINITY;
  let maxBottom = Number.NEGATIVE_INFINITY;
  for (const stroke of strokes) {
    const b = inkStrokeBounds(stroke);
    if (b.x < minX) minX = b.x;
    if (b.y < minY) minY = b.y;
    if (b.x + b.width > maxRight) maxRight = b.x + b.width;
    if (b.y + b.height > maxBottom) maxBottom = b.y + b.height;
  }
  return {
    x: minX,
    y: minY,
    width: Math.max(8, maxRight - minX),
    height: Math.max(8, maxBottom - minY),
  };
}

function roundCoord(value: number): number {
  return Math.round(Math.max(0, Math.min(inkLimits.maxCoordinate, value)) * 100) / 100;
}

export function translateInkPoints(points: readonly InkPoint[], dx: number, dy: number): readonly InkPoint[] {
  return points.map(pt => ({
    x: roundCoord(pt.x + dx),
    y: roundCoord(pt.y + dy),
    ...(pt.pressure !== undefined ? { pressure: pt.pressure } : {}),
  }));
}

export function scaleInkPoints(
  points: readonly InkPoint[],
  from: InkBounds,
  to: InkBounds,
  pad = 0,
): readonly InkPoint[] {
  const fromInnerX = from.x + pad;
  const fromInnerY = from.y + pad;
  const fromInnerW = Math.max(1, from.width - pad * 2);
  const fromInnerH = Math.max(1, from.height - pad * 2);
  const toInnerX = to.x + pad;
  const toInnerY = to.y + pad;
  const toInnerW = Math.max(1, to.width - pad * 2);
  const toInnerH = Math.max(1, to.height - pad * 2);
  return points.map(pt => {
    const nx = (pt.x - fromInnerX) / fromInnerW;
    const ny = (pt.y - fromInnerY) / fromInnerH;
    return {
      x: roundCoord(toInnerX + nx * toInnerW),
      y: roundCoord(toInnerY + ny * toInnerH),
      ...(pt.pressure !== undefined ? { pressure: pt.pressure } : {}),
    };
  });
}

export function rotateInkPoints(
  points: readonly InkPoint[],
  cx: number,
  cy: number,
  angleDeg: number,
): readonly InkPoint[] {
  const rad = (angleDeg * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  const rotated = points.map(pt => {
    const dx = pt.x - cx;
    const dy = pt.y - cy;
    const x = cx + dx * cos - dy * sin;
    const y = cy + dx * sin + dy * cos;
    if (x < minX) minX = x;
    if (y < minY) minY = y;
    return { x, y, pressure: pt.pressure };
  });
  const shiftX = minX < 0 ? -minX : 0;
  const shiftY = minY < 0 ? -minY : 0;
  return rotated.map(pt => ({
    x: roundCoord(pt.x + shiftX),
    y: roundCoord(pt.y + shiftY),
    ...(pt.pressure !== undefined ? { pressure: pt.pressure } : {}),
  }));
}

export function flipInkPoints(
  points: readonly InkPoint[],
  cx: number,
  cy: number,
  axis: 'horizontal' | 'vertical',
): readonly InkPoint[] {
  return points.map(pt => ({
    x: roundCoord(axis === 'horizontal' ? 2 * cx - pt.x : pt.x),
    y: roundCoord(axis === 'vertical' ? 2 * cy - pt.y : pt.y),
    ...(pt.pressure !== undefined ? { pressure: pt.pressure } : {}),
  }));
}

export function rotateStrokeAboutCenter(
  stroke: InkStroke,
  cx: number,
  cy: number,
  deltaDeg: number,
): { readonly points: readonly InkPoint[]; readonly rotation: number } {
  const sb = inkStrokeBounds(stroke);
  const scx = sb.x + sb.width / 2;
  const scy = sb.y + sb.height / 2;
  const rad = (deltaDeg * Math.PI) / 180;
  const mx = scx - cx;
  const my = scy - cy;
  const ncx = cx + mx * Math.cos(rad) - my * Math.sin(rad);
  const ncy = cy + mx * Math.sin(rad) + my * Math.cos(rad);
  const nextRotation = ((((stroke.rotation ?? 0) + deltaDeg) % 360) + 360) % 360;
  return {
    points: Math.abs(ncx - scx) < 1e-6 && Math.abs(ncy - scy) < 1e-6
      ? stroke.points
      : translateInkPoints(stroke.points, ncx - scx, ncy - scy),
    rotation: nextRotation,
  };
}

export function flipStrokeAboutCenter(
  stroke: InkStroke,
  cx: number,
  cy: number,
  axis: 'horizontal' | 'vertical',
): { readonly points: readonly InkPoint[]; readonly rotation: number } {
  const rot = stroke.rotation ?? 0;
  return {
    points: flipInkPoints(stroke.points, cx, cy, axis),
    rotation: (((360 - rot) % 360) + 360) % 360,
  };
}

/**
 * Build a rectangular chisel-tip SVG path whose nib is narrow horizontally and tall vertically
 * (like Excel's Highlighter without rotation), giving thin vertical strokes and thick horizontal strokes.
 */
export function buildChiselHighlighterPath(
  points: readonly { readonly x: number; readonly y: number }[],
  width: number,
): string {
  if (points.length === 0) return '';
  const hx = Math.max(1, width * 0.16);
  const hy = Math.max(2, width * 0.5);
  const f = (n: number) => n.toFixed(1);

  if (points.length === 1) {
    const p = points[0]!;
    return `M ${f(p.x - hx)} ${f(p.y - hy)} L ${f(p.x + hx)} ${f(p.y - hy)} L ${f(p.x + hx)} ${f(p.y + hy)} L ${f(p.x - hx)} ${f(p.y + hy)} Z`;
  }

  // Subdivide quadratic midpoint-smoothed polyline cleanly (matching buildSmoothSvgPath)
  const dense: { readonly x: number; readonly y: number }[] = [points[0]!];
  if (points.length === 2) {
    dense.push(points[1]!);
  } else {
    let prevMid = points[0]!;
    for (let i = 1; i < points.length - 1; i++) {
      const curr = points[i]!;
      const next = points[i + 1]!;
      const mid = { x: (curr.x + next.x) / 2, y: (curr.y + next.y) / 2 };
      const steps = 4;
      for (let s = 1; s <= steps; s++) {
        const t = s / steps;
        const u = 1 - t;
        dense.push({
          x: u * u * prevMid.x + 2 * u * t * curr.x + t * t * mid.x,
          y: u * u * prevMid.y + 2 * u * t * curr.y + t * t * mid.y,
        });
      }
      prevMid = mid;
    }
    dense.push(points[points.length - 1]!);
  }

  let d = '';
  for (let i = 0; i < dense.length - 1; i++) {
    let ax = dense[i]!.x;
    let ay = dense[i]!.y;
    let bx = dense[i + 1]!.x;
    let by = dense[i + 1]!.y;
    if (bx < ax) {
      const tx = ax; const ty = ay;
      ax = bx; ay = by;
      bx = tx; by = ty;
    }
    if (Math.abs(bx - ax) < 0.01 && Math.abs(by - ay) < 0.01) {
      d += `${d ? ' ' : ''}M ${f(ax - hx)} ${f(ay - hy)} L ${f(ax + hx)} ${f(ay - hy)} L ${f(ax + hx)} ${f(ay + hy)} L ${f(ax - hx)} ${f(ay + hy)} Z`;
    } else if (by >= ay) {
      d += `${d ? ' ' : ''}M ${f(ax - hx)} ${f(ay - hy)} L ${f(ax + hx)} ${f(ay - hy)} L ${f(bx + hx)} ${f(by - hy)} L ${f(bx + hx)} ${f(by + hy)} L ${f(bx - hx)} ${f(by + hy)} L ${f(ax - hx)} ${f(ay + hy)} Z`;
    } else {
      d += `${d ? ' ' : ''}M ${f(ax - hx)} ${f(ay + hy)} L ${f(ax - hx)} ${f(ay - hy)} L ${f(bx - hx)} ${f(by - hy)} L ${f(bx + hx)} ${f(by - hy)} L ${f(bx + hx)} ${f(by + hy)} L ${f(ax + hx)} ${f(ay + hy)} Z`;
    }
  }
  return d;
}

export function distancePointToSegment(
  px: number,
  py: number,
  ax: number,
  ay: number,
  bx: number,
  by: number,
): number {
  const abx = bx - ax;
  const aby = by - ay;
  const lenSq = abx * abx + aby * aby;
  if (lenSq <= 1e-9) {
    return Math.hypot(px - ax, py - ay);
  }
  const t = Math.max(0, Math.min(1, ((px - ax) * abx + (py - ay) * aby) / lenSq));
  const projX = ax + t * abx;
  const projY = ay + t * aby;
  return Math.hypot(px - projX, py - projY);
}

function segmentsIntersect(
  ax: number,
  ay: number,
  bx: number,
  by: number,
  cx: number,
  cy: number,
  dx: number,
  dy: number,
): boolean {
  const ccw = (p1x: number, p1y: number, p2x: number, p2y: number, p3x: number, p3y: number) =>
    (p3y - p1y) * (p2x - p1x) - (p2y - p1y) * (p3x - p1x);
  const d1 = ccw(cx, cy, dx, dy, ax, ay);
  const d2 = ccw(cx, cy, dx, dy, bx, by);
  const d3 = ccw(ax, ay, bx, by, cx, cy);
  const d4 = ccw(ax, ay, bx, by, dx, dy);
  if (((d1 > 0 && d2 < 0) || (d1 < 0 && d2 > 0)) && ((d3 > 0 && d4 < 0) || (d3 < 0 && d4 > 0))) {
    return true;
  }
  return false;
}

function distanceSegmentToSegment(
  ax: number,
  ay: number,
  bx: number,
  by: number,
  cx: number,
  cy: number,
  dx: number,
  dy: number,
): number {
  if (segmentsIntersect(ax, ay, bx, by, cx, cy, dx, dy)) return 0;
  return Math.min(
    distancePointToSegment(ax, ay, cx, cy, dx, dy),
    distancePointToSegment(bx, by, cx, cy, dx, dy),
    distancePointToSegment(cx, cy, ax, ay, bx, by),
    distancePointToSegment(dx, dy, ax, ay, bx, by),
  );
}

export function hitTestInkStroke(stroke: InkStroke, x: number, y: number, tolerance = 6): boolean {
  const threshold = Math.max(tolerance, stroke.width / 2 + 4);
  const bounds = inkStrokeBounds(stroke);
  if (
    x < bounds.x - threshold ||
    x > bounds.x + bounds.width + threshold ||
    y < bounds.y - threshold ||
    y > bounds.y + bounds.height + threshold
  ) {
    return false;
  }
  const pts = stroke.points;
  if (pts.length === 1) {
    return Math.hypot(x - pts[0]!.x, y - pts[0]!.y) <= threshold;
  }
  for (let i = 1; i < pts.length; i++) {
    const prev = pts[i - 1]!;
    const curr = pts[i]!;
    if (distancePointToSegment(x, y, prev.x, prev.y, curr.x, curr.y) <= threshold) {
      return true;
    }
  }
  return false;
}

export function strokeIntersectsSegment(
  stroke: InkStroke,
  ax: number,
  ay: number,
  bx: number,
  by: number,
  eraserRadius: number,
): boolean {
  const threshold = eraserRadius + stroke.width / 2;
  const pts = stroke.points;
  if (pts.length === 0) return false;
  if (pts.length === 1) {
    return distancePointToSegment(pts[0]!.x, pts[0]!.y, ax, ay, bx, by) <= threshold;
  }
  for (let i = 1; i < pts.length; i++) {
    const prev = pts[i - 1]!;
    const curr = pts[i]!;
    if (distanceSegmentToSegment(ax, ay, bx, by, prev.x, prev.y, curr.x, curr.y) <= threshold) {
      return true;
    }
  }
  return false;
}

export function pointInPolygon(x: number, y: number, polygon: readonly InkPoint[]): boolean {
  if (polygon.length < 3) return false;
  let inside = false;
  for (let i = 0, j = polygon.length - 1; i < polygon.length; j = i++) {
    const xi = polygon[i]!.x;
    const yi = polygon[i]!.y;
    const xj = polygon[j]!.x;
    const yj = polygon[j]!.y;
    const intersects = (yi > y) !== (yj > y) && x < ((xj - xi) * (y - yi)) / (yj - yi) + xi;
    if (intersects) inside = !inside;
  }
  return inside;
}

export function strokeInLasso(stroke: InkStroke, polygon: readonly InkPoint[]): boolean {
  if (polygon.length < 3 || stroke.points.length === 0) return false;
  for (const pt of stroke.points) {
    if (pointInPolygon(pt.x, pt.y, polygon)) return true;
  }
  const b = inkStrokeBounds(stroke);
  return pointInPolygon(b.x + b.width / 2, b.y + b.height / 2, polygon);
}

export function simplifyInkPoints(
  points: readonly InkPoint[],
  minDistance = 1.5,
  maxPoints = inkLimits.maxPointsPerStroke,
): readonly InkPoint[] {
  if (points.length <= 2) {
    return points.map(pt => ({
      x: roundCoord(pt.x),
      y: roundCoord(pt.y),
      ...(pt.pressure !== undefined ? { pressure: Math.max(0, Math.min(1, Math.round(pt.pressure * 1000) / 1000)) } : {}),
    }));
  }
  const filtered: InkPoint[] = [];
  let last = points[0]!;
  filtered.push({
    x: roundCoord(last.x),
    y: roundCoord(last.y),
    ...(last.pressure !== undefined ? { pressure: Math.max(0, Math.min(1, Math.round(last.pressure * 1000) / 1000)) } : {}),
  });
  for (let i = 1; i < points.length - 1; i++) {
    const pt = points[i]!;
    if (Math.hypot(pt.x - last.x, pt.y - last.y) >= minDistance) {
      filtered.push({
        x: roundCoord(pt.x),
        y: roundCoord(pt.y),
        ...(pt.pressure !== undefined ? { pressure: Math.max(0, Math.min(1, Math.round(pt.pressure * 1000) / 1000)) } : {}),
      });
      last = pt;
    }
  }
  const end = points[points.length - 1]!;
  filtered.push({
    x: roundCoord(end.x),
    y: roundCoord(end.y),
    ...(end.pressure !== undefined ? { pressure: Math.max(0, Math.min(1, Math.round(end.pressure * 1000) / 1000)) } : {}),
  });
  if (filtered.length <= maxPoints) return filtered;
  const step = (filtered.length - 1) / (maxPoints - 1);
  const sampled: InkPoint[] = [];
  for (let i = 0; i < maxPoints - 1; i++) {
    sampled.push(filtered[Math.round(i * step)]!);
  }
  sampled.push(filtered[filtered.length - 1]!);
  return sampled;
}

export function nextInkName(strokes: readonly InkStroke[] | undefined): string {
  const used = new Set((strokes ?? []).map(s => (s.name ?? '').toLowerCase()));
  let idx = (strokes?.length ?? 0) + 1;
  while (used.has(`ink ${idx}`)) idx++;
  return `Ink ${idx}`;
}
