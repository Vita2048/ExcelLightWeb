import type {
  Drawing3dBevelPreset,
  Drawing3dEffects,
  Resolved3dEffects,
} from '../../core/drawing-3d';

export interface Vec2 {
  readonly x: number;
  readonly y: number;
}

export interface Extruded3dMesh {
  readonly positions: Float32Array;
  readonly normals: Float32Array;
  readonly uvs: Float32Array;
  /** 0 = front cap, 1 = bevel, 2 = extrusion side wall, 3 = back cap, 4 = contour rim */
  readonly faceGroups: Uint8Array;
  readonly indices: Uint32Array;
  readonly boundingRadius: number;
}

export interface BevelProfilePoint {
  /** Normalized inset fraction from outer boundary (0 = outer, 1 = full bevel width). */
  readonly inset: number;
  /** Normalized height fraction from extrusion face (0 = base, 1 = full bevel height). */
  readonly z: number;
}

export const bevelProfiles: Readonly<Record<Drawing3dBevelPreset, readonly BevelProfilePoint[]>> = Object.freeze({
  circle: [
    { inset: 0.0, z: 0.0 },
    { inset: 0.076, z: 0.383 },
    { inset: 0.293, z: 0.707 },
    { inset: 0.617, z: 0.924 },
    { inset: 1.0, z: 1.0 },
  ],
  'relaxed-inset': [
    { inset: 0.0, z: 0.0 },
    { inset: 0.25, z: -0.2 },
    { inset: 0.65, z: -0.75 },
    { inset: 1.0, z: -1.0 },
  ],
  cross: [
    { inset: 0.0, z: 0.0 },
    { inset: 0.45, z: 0.45 },
    { inset: 0.55, z: 0.85 },
    { inset: 1.0, z: 1.0 },
  ],
  'cool-slant': [
    { inset: 0.0, z: 0.0 },
    { inset: 0.2, z: 0.65 },
    { inset: 0.85, z: 0.92 },
    { inset: 1.0, z: 1.0 },
  ],
  angle: [
    { inset: 0.0, z: 0.0 },
    { inset: 1.0, z: 1.0 },
  ],
  'soft-round': [
    { inset: 0.0, z: 0.0 },
    { inset: 0.14, z: 0.5 },
    { inset: 0.42, z: 0.82 },
    { inset: 0.74, z: 0.96 },
    { inset: 1.0, z: 1.0 },
  ],
  convex: [
    { inset: 0.0, z: 0.0 },
    { inset: 0.15, z: 0.6 },
    { inset: 0.5, z: 0.95 },
    { inset: 0.85, z: 0.82 },
    { inset: 1.0, z: 0.75 },
  ],
  slope: [
    { inset: 0.0, z: 0.0 },
    { inset: 0.35, z: 0.2 },
    { inset: 0.7, z: 0.6 },
    { inset: 1.0, z: 1.0 },
  ],
  divot: [
    { inset: 0.0, z: 0.0 },
    { inset: 0.28, z: -0.7 },
    { inset: 0.68, z: -0.35 },
    { inset: 1.0, z: 0.0 },
  ],
  riblet: [
    { inset: 0.0, z: 0.0 },
    { inset: 0.2, z: 0.8 },
    { inset: 0.45, z: 0.35 },
    { inset: 0.72, z: 0.92 },
    { inset: 1.0, z: 1.0 },
  ],
  'hard-edge': [
    { inset: 0.0, z: 0.0 },
    { inset: 0.04, z: 0.96 },
    { inset: 1.0, z: 1.0 },
  ],
  'art-deco': [
    { inset: 0.0, z: 0.0 },
    { inset: 0.0, z: 0.45 },
    { inset: 0.5, z: 0.45 },
    { inset: 0.5, z: 1.0 },
    { inset: 1.0, z: 1.0 },
  ],
});

const svgCmdRegex = /[a-zA-Z]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/g;

function signedArea(poly: readonly Vec2[]): number {
  let area = 0;
  for (let i = 0; i < poly.length; i++) {
    const a = poly[i]!;
    const b = poly[(i + 1) % poly.length]!;
    area += a.x * b.y - b.x * a.y;
  }
  return area * 0.5;
}

function dedupePolygon(raw: readonly Vec2[]): Vec2[] {
  const out: Vec2[] = [];
  for (const pt of raw) {
    if (!Number.isFinite(pt.x) || !Number.isFinite(pt.y)) continue;
    const prev = out.at(-1);
    if (!prev || Math.hypot(pt.x - prev.x, pt.y - prev.y) > 1e-4) {
      out.push(pt);
    }
  }
  if (out.length >= 2) {
    const first = out[0]!;
    const last = out[out.length - 1]!;
    if (Math.hypot(first.x - last.x, first.y - last.y) <= 1e-4) {
      out.pop();
    }
  }
  return out;
}

function arcToCubicSamples(
  x1: number,
  y1: number,
  rxIn: number,
  ryIn: number,
  phiDeg: number,
  largeArc: boolean,
  sweep: boolean,
  x2: number,
  y2: number,
  steps: number,
): Vec2[] {
  let rx = Math.abs(rxIn);
  let ry = Math.abs(ryIn);
  if (rx < 1e-6 || ry < 1e-6) return [{ x: x2, y: y2 }];
  const phi = (phiDeg * Math.PI) / 180;
  const cosPhi = Math.cos(phi);
  const sinPhi = Math.sin(phi);
  const dx = (x1 - x2) * 0.5;
  const dy = (y1 - y2) * 0.5;
  const x1p = cosPhi * dx + sinPhi * dy;
  const y1p = -sinPhi * dx + cosPhi * dy;

  const rxSq = rx * rx;
  const rySq = ry * ry;
  const x1pSq = x1p * x1p;
  const y1pSq = y1p * y1p;
  const lambda = x1pSq / rxSq + y1pSq / rySq;
  if (lambda > 1) {
    const s = Math.sqrt(lambda);
    rx *= s;
    ry *= s;
  }

  const rx2 = rx * rx;
  const ry2 = ry * ry;
  const num = Math.max(0, rx2 * ry2 - rx2 * y1pSq - ry2 * x1pSq);
  const den = Math.max(1e-12, rx2 * y1pSq + ry2 * x1pSq);
  const coef = (largeArc === sweep ? -1 : 1) * Math.sqrt(num / den);
  const cxp = (coef * rx * y1p) / ry;
  const cyp = (coef * -ry * x1p) / rx;
  const cx = cosPhi * cxp - sinPhi * cyp + (x1 + x2) * 0.5;
  const cy = sinPhi * cxp + cosPhi * cyp + (y1 + y2) * 0.5;

  const vecAngle = (ux: number, uy: number, vx: number, vy: number) => {
    const dot = ux * vx + uy * vy;
    const len = Math.max(1e-12, Math.hypot(ux, uy) * Math.hypot(vx, vy));
    const ang = Math.acos(Math.max(-1, Math.min(1, dot / len)));
    return ux * vy - uy * vx < 0 ? -ang : ang;
  };

  const theta1 = vecAngle(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry);
  let dTheta = vecAngle(
    (x1p - cxp) / rx,
    (y1p - cyp) / ry,
    (-x1p - cxp) / rx,
    (-y1p - cyp) / ry,
  );
  if (!sweep && dTheta > 0) dTheta -= Math.PI * 2;
  if (sweep && dTheta < 0) dTheta += Math.PI * 2;

  const pts: Vec2[] = [];
  for (let i = 1; i <= steps; i++) {
    const t = theta1 + (dTheta * i) / steps;
    const px = rx * Math.cos(t);
    const py = ry * Math.sin(t);
    pts.push({
      x: cosPhi * px - sinPhi * py + cx,
      y: sinPhi * px + cosPhi * py + cy,
    });
  }
  return pts;
}

/**
 * Parses an SVG path string into normalized closed 2D polygons with CCW winding.
 */
export function svgPathToPolygons(d: string, curveSteps = 24): Vec2[][] {
  const tokens = d.match(svgCmdRegex);
  if (!tokens || tokens.length === 0) return [];
  const polygons: Vec2[][] = [];
  let current: Vec2[] = [];
  let i = 0;
  let cmd = '';
  let cx = 0;
  let cy = 0;
  let startX = 0;
  let startY = 0;
  let lastCpX = 0;
  let lastCpY = 0;
  let lastCmd = '';

  const isCmd = (tok: string) => /^[a-zA-Z]$/u.test(tok);
  const nextNum = (): number => Number(tokens[i++] ?? '0');
  const flush = () => {
    const clean = dedupePolygon(current);
    if (clean.length >= 3) {
      if (signedArea(clean) < 0) clean.reverse();
      polygons.push(clean);
    }
    current = [];
  };

  while (i < tokens.length) {
    if (isCmd(tokens[i]!)) {
      cmd = tokens[i++]!;
    } else if (!cmd) {
      break;
    }

    const rel = cmd === cmd.toLowerCase();
    const upper = cmd.toUpperCase();

    if (upper === 'M') {
      flush();
      const x = (rel ? cx : 0) + nextNum();
      const y = (rel ? cy : 0) + nextNum();
      cx = x;
      cy = y;
      startX = x;
      startY = y;
      current.push({ x, y });
      cmd = rel ? 'l' : 'L';
    } else if (upper === 'L') {
      const x = (rel ? cx : 0) + nextNum();
      const y = (rel ? cy : 0) + nextNum();
      cx = x;
      cy = y;
      current.push({ x, y });
    } else if (upper === 'H') {
      cx = (rel ? cx : 0) + nextNum();
      current.push({ x: cx, y: cy });
    } else if (upper === 'V') {
      cy = (rel ? cy : 0) + nextNum();
      current.push({ x: cx, y: cy });
    } else if (upper === 'C') {
      const x1 = (rel ? cx : 0) + nextNum();
      const y1 = (rel ? cy : 0) + nextNum();
      const x2 = (rel ? cx : 0) + nextNum();
      const y2 = (rel ? cy : 0) + nextNum();
      const x = (rel ? cx : 0) + nextNum();
      const y = (rel ? cy : 0) + nextNum();
      for (let s = 1; s <= curveSteps; s++) {
        const t = s / curveSteps;
        const mt = 1 - t;
        current.push({
          x: mt * mt * mt * cx + 3 * mt * mt * t * x1 + 3 * mt * t * t * x2 + t * t * t * x,
          y: mt * mt * mt * cy + 3 * mt * mt * t * y1 + 3 * mt * t * t * y2 + t * t * t * y,
        });
      }
      lastCpX = x2;
      lastCpY = y2;
      cx = x;
      cy = y;
    } else if (upper === 'S') {
      const refX = lastCmd === 'C' || lastCmd === 'S' ? 2 * cx - lastCpX : cx;
      const refY = lastCmd === 'C' || lastCmd === 'S' ? 2 * cy - lastCpY : cy;
      const x2 = (rel ? cx : 0) + nextNum();
      const y2 = (rel ? cy : 0) + nextNum();
      const x = (rel ? cx : 0) + nextNum();
      const y = (rel ? cy : 0) + nextNum();
      for (let s = 1; s <= curveSteps; s++) {
        const t = s / curveSteps;
        const mt = 1 - t;
        current.push({
          x: mt * mt * mt * cx + 3 * mt * mt * t * refX + 3 * mt * t * t * x2 + t * t * t * x,
          y: mt * mt * mt * cy + 3 * mt * mt * t * refY + 3 * mt * t * t * y2 + t * t * t * y,
        });
      }
      lastCpX = x2;
      lastCpY = y2;
      cx = x;
      cy = y;
    } else if (upper === 'Q') {
      const x1 = (rel ? cx : 0) + nextNum();
      const y1 = (rel ? cy : 0) + nextNum();
      const x = (rel ? cx : 0) + nextNum();
      const y = (rel ? cy : 0) + nextNum();
      for (let s = 1; s <= curveSteps; s++) {
        const t = s / curveSteps;
        const mt = 1 - t;
        current.push({
          x: mt * mt * cx + 2 * mt * t * x1 + t * t * x,
          y: mt * mt * cy + 2 * mt * t * y1 + t * t * y,
        });
      }
      lastCpX = x1;
      lastCpY = y1;
      cx = x;
      cy = y;
    } else if (upper === 'T') {
      const x1 = lastCmd === 'Q' || lastCmd === 'T' ? 2 * cx - lastCpX : cx;
      const y1 = lastCmd === 'Q' || lastCmd === 'T' ? 2 * cy - lastCpY : cy;
      const x = (rel ? cx : 0) + nextNum();
      const y = (rel ? cy : 0) + nextNum();
      for (let s = 1; s <= curveSteps; s++) {
        const t = s / curveSteps;
        const mt = 1 - t;
        current.push({
          x: mt * mt * cx + 2 * mt * t * x1 + t * t * x,
          y: mt * mt * cy + 2 * mt * t * y1 + t * t * y,
        });
      }
      lastCpX = x1;
      lastCpY = y1;
      cx = x;
      cy = y;
    } else if (upper === 'A') {
      const rx = nextNum();
      const ry = nextNum();
      const rot = nextNum();
      const largeArc = nextNum() !== 0;
      const sweep = nextNum() !== 0;
      const x = (rel ? cx : 0) + nextNum();
      const y = (rel ? cy : 0) + nextNum();
      const arcPts = arcToCubicSamples(cx, cy, rx, ry, rot, largeArc, sweep, x, y, Math.max(curveSteps, 24));
      current.push(...arcPts);
      cx = x;
      cy = y;
    } else if (upper === 'Z') {
      cx = startX;
      cy = startY;
      flush();
      cmd = '';
    } else {
      break;
    }
    lastCmd = upper;
  }
  flush();
  return polygons;
}

function pointInTriangle(p: Vec2, a: Vec2, b: Vec2, c: Vec2): boolean {
  const cross = (o: Vec2, u: Vec2, v: Vec2) => (u.x - o.x) * (v.y - o.y) - (u.y - o.y) * (v.x - o.x);
  const d1 = cross(p, a, b);
  const d2 = cross(p, b, c);
  const d3 = cross(p, c, a);
  const hasNeg = d1 < -1e-6 || d2 < -1e-6 || d3 < -1e-6;
  const hasPos = d1 > 1e-6 || d2 > 1e-6 || d3 > 1e-6;
  return !(hasNeg && hasPos);
}

/**
 * Triangulates a simple CCW 2D polygon using ear clipping.
 */
export function triangulatePolygon(poly: readonly Vec2[]): number[] {
  const n = poly.length;
  if (n < 3) return [];
  if (n === 3) return [0, 1, 2];

  const verts = Array.from({ length: n }, (_, i) => i);
  const out: number[] = [];
  let guard = 0;
  const maxIter = n * n + 8;

  while (verts.length > 3 && guard++ < maxIter) {
    let clipped = false;
    for (let i = 0; i < verts.length; i++) {
      const iPrev = verts[(i - 1 + verts.length) % verts.length]!;
      const iCurr = verts[i]!;
      const iNext = verts[(i + 1) % verts.length]!;
      const a = poly[iPrev]!;
      const b = poly[iCurr]!;
      const c = poly[iNext]!;
      const cross = (b.x - a.x) * (c.y - a.y) - (b.y - a.y) * (c.x - a.x);
      if (cross <= 1e-6) continue;

      let contains = false;
      for (let j = 0; j < verts.length; j++) {
        const idx = verts[j]!;
        if (idx === iPrev || idx === iCurr || idx === iNext) continue;
        if (pointInTriangle(poly[idx]!, a, b, c)) {
          contains = true;
          break;
        }
      }
      if (!contains) {
        out.push(iPrev, iCurr, iNext);
        verts.splice(i, 1);
        clipped = true;
        break;
      }
    }
    if (!clipped) {
      // Fallback fan for degenerate/nearly-collinear input
      for (let i = 1; i < verts.length - 1; i++) {
        out.push(verts[0]!, verts[i]!, verts[i + 1]!);
      }
      return out;
    }
  }
  if (verts.length === 3) {
    out.push(verts[0]!, verts[1]!, verts[2]!);
  }
  return out;
}

function computeInwardInsetPolygon(poly: readonly Vec2[], inset: number): Vec2[] {
  if (inset === 0) return poly.map(p => ({ x: p.x, y: p.y }));
  const n = poly.length;
  let cx = 0;
  let cy = 0;
  for (const p of poly) {
    cx += p.x;
    cy += p.y;
  }
  cx /= n;
  cy /= n;

  const out: Vec2[] = [];
  for (let i = 0; i < n; i++) {
    const prev = poly[(i - 1 + n) % n]!;
    const curr = poly[i]!;
    const next = poly[(i + 1) % n]!;
    const e1x = curr.x - prev.x;
    const e1y = curr.y - prev.y;
    const e2x = next.x - curr.x;
    const e2y = next.y - curr.y;
    const l1 = Math.hypot(e1x, e1y) || 1;
    const l2 = Math.hypot(e2x, e2y) || 1;
    // CCW inward normals: (-dy, dx)
    const n1x = -e1y / l1;
    const n1y = e1x / l1;
    const n2x = -e2y / l2;
    const n2y = e2x / l2;
    let bx = n1x + n2x;
    let by = n1y + n2y;
    const bl = Math.hypot(bx, by);
    if (bl < 1e-4) {
      bx = n1x;
      by = n1y;
    } else {
      bx /= bl;
      by /= bl;
    }
    const dot = Math.max(0.35, bx * n1x + by * n1y);
    const miter = Math.min(inset / dot, inset * 2.5);
    const nx = curr.x + bx * miter;
    const ny = curr.y + by * miter;
    // Clamp inward displacement so polygons never invert inside out
    const maxShift = Math.hypot(cx - curr.x, cy - curr.y) * 0.82;
    const actualShift = Math.hypot(nx - curr.x, ny - curr.y);
    if (inset > 0 && actualShift > maxShift && actualShift > 1e-5) {
      const k = maxShift / actualShift;
      out.push({ x: curr.x + (nx - curr.x) * k, y: curr.y + (ny - curr.y) * k });
    } else {
      out.push({ x: nx, y: ny });
    }
  }
  return out;
}

const ptToPx = 96 / 72;

export function buildExtruded3dMesh(
  rawPolygons: readonly (readonly Vec2[])[],
  width: number,
  height: number,
  resolved: Resolved3dEffects | Drawing3dEffects,
): Extruded3dMesh {
  const safeW = Math.max(1, width);
  const safeH = Math.max(1, height);
  const cx = safeW * 0.5;
  const cy = safeH * 0.5;
  const polygons = rawPolygons.length > 0
    ? rawPolygons
    : [[{ x: 0, y: 0 }, { x: safeW, y: 0 }, { x: safeW, y: safeH }, { x: 0, y: safeH }]];

  const halfDepth = ((resolved.extrusionH ?? 0) * ptToPx) * 0.5;
  const contourPx = Math.max(0, (resolved.contourW ?? 0) * ptToPx);
  const topBev = resolved.topBevel;
  const botBev = resolved.bottomBevel;
  const topW = topBev ? Math.min(Math.min(safeW, safeH) * 0.25, topBev.widthPt * ptToPx * 0.55) : 0;
  const topH = topBev ? topBev.heightPt * ptToPx : 0;
  const botW = botBev ? Math.min(Math.min(safeW, safeH) * 0.25, botBev.widthPt * ptToPx * 0.55) : 0;
  const botH = botBev ? botBev.heightPt * ptToPx : 0;

  const posArr: number[] = [];
  const normArr: number[] = [];
  const uvArr: number[] = [];
  const groupArr: number[] = [];
  const idxArr: number[] = [];

  const pushVertex = (
    x: number,
    y: number,
    z: number,
    nx: number,
    ny: number,
    nz: number,
    u: number,
    v: number,
    group: number,
  ): number => {
    const id = posArr.length / 3;
    posArr.push(x - cx, -(y - cy), z);
    const nl = Math.hypot(nx, ny, nz) || 1;
    normArr.push(nx / nl, ny / nl, nz / nl);
    uvArr.push(u, v);
    groupArr.push(group);
    return id;
  };

  const pushTri = (
    ax: number, ay: number, az: number,
    bx: number, by: number, bz: number,
    dx: number, dy: number, dz: number,
    group: number,
    nOverride?: readonly [number, number, number],
  ) => {
    // Compute normals directly in 3D Y-up coordinates so bevel rings face outward/upward cleanly.
    const ax3 = ax - cx;
    const ay3 = -(ay - cy);
    const bx3 = bx - cx;
    const by3 = -(by - cy);
    const dx3 = dx - cx;
    const dy3 = -(dy - cy);
    const e1x = bx3 - ax3;
    const e1y = by3 - ay3;
    const e1z = bz - az;
    const e2x = dx3 - ax3;
    const e2y = dy3 - ay3;
    const e2z = dz - az;
    const nx = nOverride ? nOverride[0] : (e1y * e2z - e1z * e2y);
    const ny = nOverride ? nOverride[1] : (e1z * e2x - e1x * e2z);
    const nz = nOverride ? nOverride[2] : (e1x * e2y - e1y * e2x);
    const i0 = pushVertex(ax, ay, az, nx, ny, nz, ax / safeW, ay / safeH, group);
    const i1 = pushVertex(bx, by, bz, nx, ny, nz, bx / safeW, by / safeH, group);
    const i2 = pushVertex(dx, dy, dz, nx, ny, nz, dx / safeW, dy / safeH, group);
    idxArr.push(i0, i1, i2);
  };

  for (const polyIn of polygons) {
    const poly = dedupePolygon(polyIn);
    if (poly.length < 3) continue;
    if (signedArea(poly) < 0) poly.reverse();
    const n = poly.length;

    const topProfile = topBev && (topW > 0 || topH > 0)
      ? bevelProfiles[topBev.preset]
      : [{ inset: 0, z: 0 }];
    const botProfile = botBev && (botW > 0 || botH > 0)
      ? bevelProfiles[botBev.preset]
      : [{ inset: 0, z: 0 }];

    const topRings = topProfile.map(pt => ({
      pts: computeInwardInsetPolygon(poly, pt.inset * topW),
      z: halfDepth + pt.z * topH,
    }));
    const botRings = botProfile.map(pt => ({
      pts: computeInwardInsetPolygon(poly, pt.inset * botW),
      z: -halfDepth - pt.z * botH,
    }));

    const frontRing = topRings[topRings.length - 1]!;
    const backRing = botRings[botRings.length - 1]!;

    // Front cap (group 0)
    const frontTris = triangulatePolygon(frontRing.pts);
    for (let t = 0; t < frontTris.length; t += 3) {
      const a = frontRing.pts[frontTris[t]!]!;
      const b = frontRing.pts[frontTris[t + 1]!]!;
      const c = frontRing.pts[frontTris[t + 2]!]!;
      pushTri(
        a.x, a.y, frontRing.z,
        b.x, b.y, frontRing.z,
        c.x, c.y, frontRing.z,
        0,
        [0, 0, 1],
      );
    }

    // Back cap (group 3)
    const backTris = triangulatePolygon(backRing.pts);
    for (let t = 0; t < backTris.length; t += 3) {
      const a = backRing.pts[backTris[t]!]!;
      const b = backRing.pts[backTris[t + 2]!]!;
      const c = backRing.pts[backTris[t + 1]!]!;
      pushTri(
        a.x, a.y, backRing.z,
        b.x, b.y, backRing.z,
        c.x, c.y, backRing.z,
        3,
        [0, 0, -1],
      );
    }

    // Top bevel rings (group 1)
    for (let r = 0; r < topRings.length - 1; r++) {
      const r0 = topRings[r]!;
      const r1 = topRings[r + 1]!;
      for (let i = 0; i < n; i++) {
        const j = (i + 1) % n;
        const a = r0.pts[i]!;
        const b = r0.pts[j]!;
        const c = r1.pts[j]!;
        const d = r1.pts[i]!;
        pushTri(a.x, a.y, r0.z, b.x, b.y, r0.z, c.x, c.y, r1.z, 1);
        pushTri(a.x, a.y, r0.z, c.x, c.y, r1.z, d.x, d.y, r1.z, 1);
      }
    }

    // Bottom bevel rings (group 1)
    for (let r = 0; r < botRings.length - 1; r++) {
      const r0 = botRings[r]!;
      const r1 = botRings[r + 1]!;
      for (let i = 0; i < n; i++) {
        const j = (i + 1) % n;
        const a = r1.pts[i]!;
        const b = r1.pts[j]!;
        const c = r0.pts[j]!;
        const d = r0.pts[i]!;
        pushTri(a.x, a.y, r1.z, b.x, b.y, r1.z, c.x, c.y, r0.z, 1);
        pushTri(a.x, a.y, r1.z, c.x, c.y, r0.z, d.x, d.y, r0.z, 1);
      }
    }

    // Extrusion side wall (group 2)
    if (halfDepth > 0.01) {
      for (let i = 0; i < n; i++) {
        const j = (i + 1) % n;
        const a = poly[i]!;
        const b = poly[j]!;
        const dx = b.x - a.x;
        const dy = b.y - a.y;
        const len = Math.hypot(dx, dy) || 1;
        // Outward normal in 3D Y-up space for CCW polygon in SVG space
        const nx = dy / len;
        const ny = dx / len;
        pushTri(a.x, a.y, -halfDepth, b.x, b.y, -halfDepth, b.x, b.y, halfDepth, 2, [nx, ny, 0]);
        pushTri(a.x, a.y, -halfDepth, b.x, b.y, halfDepth, a.x, a.y, halfDepth, 2, [nx, ny, 0]);
      }
    }

    // Optional contour rim around front face (group 4), placed at base depth so it never cuts across the top bevel
    if (contourPx > 0.25) {
      const outer = computeInwardInsetPolygon(poly, -contourPx);
      const zRim = halfDepth;
      for (let i = 0; i < n; i++) {
        const j = (i + 1) % n;
        const p0 = poly[i]!;
        const p1 = poly[j]!;
        const o0 = outer[i]!;
        const o1 = outer[j]!;
        pushTri(o0.x, o0.y, zRim, o1.x, o1.y, zRim, p1.x, p1.y, zRim, 4, [0, 0, 1]);
        pushTri(o0.x, o0.y, zRim, p1.x, p1.y, zRim, p0.x, p0.y, zRim, 4, [0, 0, 1]);
      }
    }
  }

  let maxR = 0;
  for (let i = 0; i < posArr.length; i += 3) {
    const r = Math.hypot(posArr[i]!, posArr[i + 1]!, posArr[i + 2]!);
    if (r > maxR) maxR = r;
  }

  return {
    positions: new Float32Array(posArr),
    normals: new Float32Array(normArr),
    uvs: new Float32Array(uvArr),
    faceGroups: new Uint8Array(groupArr),
    indices: new Uint32Array(idxArr),
    boundingRadius: maxR,
  };
}

export type Mat4 = readonly [
  number, number, number, number,
  number, number, number, number,
  number, number, number, number,
  number, number, number, number,
];

export type Mat3 = readonly [
  number, number, number,
  number, number, number,
  number, number, number,
];

export interface CameraMatrices {
  readonly modelView: Float32Array;
  readonly projection: Float32Array;
  readonly normalMatrix: Float32Array;
  readonly cameraDist: number;
}

function mulMat4(a: Float32Array, b: Float32Array): Float32Array {
  const out = new Float32Array(16);
  for (let col = 0; col < 4; col++) {
    for (let row = 0; row < 4; row++) {
      out[col * 4 + row] =
        a[0 * 4 + row]! * b[col * 4 + 0]! +
        a[1 * 4 + row]! * b[col * 4 + 1]! +
        a[2 * 4 + row]! * b[col * 4 + 2]! +
        a[3 * 4 + row]! * b[col * 4 + 3]!;
    }
  }
  return out;
}

function rotXMat(rad: number): Float32Array {
  const c = Math.cos(rad);
  const s = Math.sin(rad);
  return new Float32Array([
    1, 0, 0, 0,
    0, c, s, 0,
    0, -s, c, 0,
    0, 0, 0, 1,
  ]);
}

function rotYMat(rad: number): Float32Array {
  const c = Math.cos(rad);
  const s = Math.sin(rad);
  return new Float32Array([
    c, 0, -s, 0,
    0, 1, 0, 0,
    s, 0, c, 0,
    0, 0, 0, 1,
  ]);
}

function rotZMat(rad: number): Float32Array {
  const c = Math.cos(rad);
  const s = Math.sin(rad);
  return new Float32Array([
    c, s, 0, 0,
    -s, c, 0, 0,
    0, 0, 1, 0,
    0, 0, 0, 1,
  ]);
}

function translateMat(x: number, y: number, z: number): Float32Array {
  return new Float32Array([
    1, 0, 0, 0,
    0, 1, 0, 0,
    0, 0, 1, 0,
    x, y, z, 1,
  ]);
}

function orthoMat(l: number, r: number, b: number, t: number, n: number, f: number): Float32Array {
  return new Float32Array([
    2 / (r - l), 0, 0, 0,
    0, 2 / (t - b), 0, 0,
    0, 0, -2 / (f - n), 0,
    -(r + l) / (r - l), -(t + b) / (t - b), -(f + n) / (f - n), 1,
  ]);
}

function perspectiveMat(fovRad: number, aspect: number, n: number, f: number): Float32Array {
  const t = 1 / Math.tan(fovRad * 0.5);
  return new Float32Array([
    t / aspect, 0, 0, 0,
    0, t, 0, 0,
    0, 0, (f + n) / (n - f), -1,
    0, 0, (2 * f * n) / (n - f), 0,
  ]);
}

export function compute3dRenderPadding(
  width: number,
  height: number,
  resolved: Resolved3dEffects | Drawing3dEffects,
): number {
  const extPx = (resolved.extrusionH ?? 0) * ptToPx;
  const bevPx = Math.max(
    (resolved.topBevel?.heightPt ?? 0) * ptToPx,
    (resolved.bottomBevel?.heightPt ?? 0) * ptToPx,
    (resolved.topBevel?.widthPt ?? 0) * ptToPx * 0.4,
  );
  const contourPx = (resolved.contourW ?? 0) * ptToPx;
  const distPx = Math.abs((resolved.distanceFromGroundPt ?? 0) * ptToPx);
  const rotTilt = Math.max(
    Math.abs(Math.sin(((resolved.rotX ?? 0) * Math.PI) / 180)),
    Math.abs(Math.sin(((resolved.rotY ?? 0) * Math.PI) / 180)),
  );
  const diagBoost = Math.hypot(width, height) * 0.25 * rotTilt;
  return Math.min(260, Math.max(24, Math.ceil(extPx + bevPx + contourPx + distPx + diagBoost + 18)));
}

export function buildCameraMatrices(
  canvasW: number,
  canvasH: number,
  resolved: Resolved3dEffects | Drawing3dEffects,
  boundingRadius = 100,
): CameraMatrices {
  const rx = ((resolved.rotX ?? 0) * Math.PI) / 180;
  const ry = ((resolved.rotY ?? 0) * Math.PI) / 180;
  const rz = ((resolved.rotZ ?? 0) * Math.PI) / 180;
  const fovDeg = resolved.fov ?? 0;
  const distZ = (resolved.distanceFromGroundPt ?? 0) * ptToPx;

  const rot = mulMat4(rotZMat(rz), mulMat4(rotXMat(rx), rotYMat(ry)));
  const span = Math.max(boundingRadius * 2.4, Math.max(canvasW, canvasH) * 1.5);
  const cameraDist = fovDeg > 0.5
    ? Math.max(span, (canvasH * 0.5) / Math.tan((fovDeg * Math.PI) / 360))
    : Math.max(span * 2, 1200);

  const modelView = mulMat4(translateMat(0, 0, -cameraDist + distZ * 0.2), rot);
  const near = Math.max(1, cameraDist - span * 2.5);
  const far = cameraDist + span * 2.5;
  const projection = fovDeg > 0.5
    ? perspectiveMat((fovDeg * Math.PI) / 180, Math.max(0.01, canvasW / Math.max(1, canvasH)), near, far)
    : orthoMat(-canvasW * 0.5, canvasW * 0.5, -canvasH * 0.5, canvasH * 0.5, near, far);

  // Upper-left 3x3 of pure rotation matrix is orthonormal so it equals its inverse-transpose
  const normalMatrix = new Float32Array([
    rot[0]!, rot[1]!, rot[2]!,
    rot[4]!, rot[5]!, rot[6]!,
    rot[8]!, rot[9]!, rot[10]!,
  ]);

  return { modelView, projection, normalMatrix, cameraDist };
}
