import { ecma376Presets, type EcmaHandle, type EcmaPresetDef } from './ecma376-presets';
import type { ShapeAdjustmentHandle, ShapeSvgGeometry, ShapeSvgPathSegment } from './shape-geometry';

const DEG60K_TO_RAD = Math.PI / 10_800_000;
const RAD_TO_DEG60K = 10_800_000 / Math.PI;
const FULL_CIRCLE_60K = 21_600_000;

function fmt(n: number): string {
  if (!Number.isFinite(n)) return '0';
  const rounded = Math.round(n * 100) / 100;
  return rounded === 0 ? '0' : String(rounded);
}

function clamp(v: number, lo: number, hi: number): number {
  return Math.max(lo, Math.min(hi, v));
}

function round4(v: number): number {
  return Math.round(v * 10_000) / 10_000;
}

/** Converts an ECMA-376 polar/swing angle (from ellipse center) to parametric/eccentric angle. */
function swingToEccentric(theta: number, rx: number, ry: number): number {
  if (rx === ry || rx === 0 || ry === 0) return theta;
  return Math.atan2(rx * Math.sin(theta), ry * Math.cos(theta));
}

function resolveArg(token: string, vars: Record<string, number>): number {
  const cached = vars[token];
  if (cached !== undefined) return cached;
  const num = Number(token);
  return Number.isFinite(num) ? num : 0;
}

function evalFormula(fmla: string, vars: Record<string, number>): number {
  const parts = fmla.trim().split(/\s+/);
  const op = parts[0] ?? '';
  const a = parts.length > 1 ? resolveArg(parts[1]!, vars) : 0;
  const b = parts.length > 2 ? resolveArg(parts[2]!, vars) : 0;
  const c = parts.length > 3 ? resolveArg(parts[3]!, vars) : 0;
  let result: number;
  switch (op) {
    case 'val':
      result = a;
      break;
    case '*/':
      result = c === 0 ? 0 : (a * b) / c;
      break;
    case '+-':
      result = a + b - c;
      break;
    case '+/':
      result = c === 0 ? 0 : (a + b) / c;
      break;
    case '?:':
      result = a > 0 ? b : c;
      break;
    case 'abs':
      result = Math.abs(a);
      break;
    case 'at2':
      result = Math.atan2(b, a) * RAD_TO_DEG60K;
      break;
    case 'cat2':
      result = a * Math.cos(Math.atan2(c, b));
      break;
    case 'cos':
      result = a * Math.cos(b * DEG60K_TO_RAD);
      break;
    case 'max':
      result = Math.max(a, b);
      break;
    case 'min':
      result = Math.min(a, b);
      break;
    case 'mod':
      result = Math.sqrt(a * a + b * b + c * c);
      break;
    case 'pin':
      result = b < a ? a : b > c ? c : b;
      break;
    case 'sat2':
      result = a * Math.sin(Math.atan2(c, b));
      break;
    case 'sin':
      result = a * Math.sin(b * DEG60K_TO_RAD);
      break;
    case 'sqrt':
      result = Math.sqrt(Math.max(0, a));
      break;
    case 'tan':
      result = a * Math.tan(b * DEG60K_TO_RAD);
      break;
    default:
      result = a;
      break;
  }
  return Number.isFinite(result) ? result : 0;
}

function initVars(w: number, h: number): Record<string, number> {
  const ss = Math.min(w, h);
  const ls = Math.max(w, h);
  return {
    l: 0,
    t: 0,
    r: w,
    b: h,
    w,
    h,
    hc: w / 2,
    vc: h / 2,
    wd2: w / 2,
    wd3: w / 3,
    wd4: w / 4,
    wd5: w / 5,
    wd6: w / 6,
    wd8: w / 8,
    wd10: w / 10,
    wd12: w / 12,
    wd32: w / 32,
    hd2: h / 2,
    hd3: h / 3,
    hd4: h / 4,
    hd5: h / 5,
    hd6: h / 6,
    hd8: h / 8,
    hd10: h / 10,
    hd12: h / 12,
    hd32: h / 32,
    ss,
    ls,
    ssd2: ss / 2,
    ssd4: ss / 4,
    ssd6: ss / 6,
    ssd8: ss / 8,
    ssd16: ss / 16,
    ssd32: ss / 32,
    cd2: 10_800_000,
    cd3: 7_200_000,
    cd4: 5_400_000,
    cd8: 2_700_000,
    '3cd4': 16_200_000,
    '3cd8': 8_100_000,
    '5cd8': 13_500_000,
    '7cd8': 18_900_000,
  };
}

function evaluatePresetVars(
  def: EcmaPresetDef,
  w: number,
  h: number,
  adjustments?: Readonly<Record<string, number>>,
  rawOverrides?: Readonly<Record<string, number>>,
): Record<string, number> {
  const vars = initVars(w, h);
  if (def.av) {
    for (const [name, fmla] of def.av) {
      const override = rawOverrides?.[name];
      if (override !== undefined && Number.isFinite(override)) {
        vars[name] = override;
        continue;
      }
      const adjVal = adjustments?.[name] ?? (name === 'adj' ? adjustments?.adj1 : undefined);
      vars[name] = adjVal !== undefined && Number.isFinite(adjVal)
        ? adjVal * 100_000
        : evalFormula(fmla, vars);
    }
  }
  if (def.gd) {
    for (const [name, fmla] of def.gd) {
      vars[name] = evalFormula(fmla, vars);
    }
  }
  return vars;
}

function toNormalizedAdjKey(gdRef: string): string {
  return gdRef === 'adj' ? 'adj1' : gdRef;
}

function handlePrimaryRef(h: EcmaHandle): string | undefined {
  return h.gdRefX ?? h.gdRefY ?? h.gdRefR ?? h.gdRefAng;
}

function normalizePresetName(preset: string): string {
  return preset === 'textBox' ? 'rect' : preset;
}

export function getEcmaPresetAdjustmentNames(preset: string): readonly string[] | undefined {
  const def = ecma376Presets[normalizePresetName(preset)];
  if (!def) return undefined;
  return def.av ? def.av.map(([name]) => name) : [];
}

export function evaluateEcmaPresetGeometry(
  preset: string,
  width: number,
  height: number,
  adjustments?: Readonly<Record<string, number>>,
): ShapeSvgGeometry | undefined {
  const def = ecma376Presets[normalizePresetName(preset)];
  if (!def) return undefined;
  const w = Math.max(1, width);
  const h = Math.max(1, height);
  const vars = evaluatePresetVars(def, w, h, adjustments);

  const paths: ShapeSvgPathSegment[] = [];
  for (const p of def.paths) {
    const sx = p.w && p.w > 0 ? w / p.w : 1;
    const sy = p.h && p.h > 0 ? h / p.h : 1;
    const dParts: string[] = [];
    let cx = 0;
    let cy = 0;
    let sx0 = 0;
    let sy0 = 0;

    for (const cmd of p.cmds) {
      switch (cmd[0]) {
        case 'M': {
          cx = resolveArg(cmd[1], vars);
          cy = resolveArg(cmd[2], vars);
          sx0 = cx;
          sy0 = cy;
          dParts.push(`M ${fmt(cx * sx)} ${fmt(cy * sy)}`);
          break;
        }
        case 'L': {
          cx = resolveArg(cmd[1], vars);
          cy = resolveArg(cmd[2], vars);
          dParts.push(`L ${fmt(cx * sx)} ${fmt(cy * sy)}`);
          break;
        }
        case 'A': {
          const wR = resolveArg(cmd[1], vars);
          const hR = resolveArg(cmd[2], vars);
          const stAng = resolveArg(cmd[3], vars) * DEG60K_TO_RAD;
          const swAng = resolveArg(cmd[4], vars) * DEG60K_TO_RAD;
          const absWR = Math.abs(wR);
          const absHR = Math.abs(hR);
          const rx = absWR * sx;
          const ry = absHR * sy;
          const a1 = swingToEccentric(stAng, absWR, absHR);
          const ex = cx - absWR * Math.cos(a1);
          const ey = cy - absHR * Math.sin(a1);
          if (Math.abs(swAng) >= 2 * Math.PI - 1e-5) {
            const midAng = a1 + (swAng >= 0 ? Math.PI : -Math.PI);
            const mx = ex + absWR * Math.cos(midAng);
            const my = ey + absHR * Math.sin(midAng);
            const nx = ex + absWR * Math.cos(a1);
            const ny = ey + absHR * Math.sin(a1);
            const sweep = swAng >= 0 ? 1 : 0;
            dParts.push(
              `A ${fmt(rx)} ${fmt(ry)} 0 1 ${sweep} ${fmt(mx * sx)} ${fmt(my * sy)}`,
              `A ${fmt(rx)} ${fmt(ry)} 0 1 ${sweep} ${fmt(nx * sx)} ${fmt(ny * sy)}`,
            );
            cx = nx;
            cy = ny;
          } else {
            const a2 = swingToEccentric(stAng + swAng, absWR, absHR);
            const nx = ex + absWR * Math.cos(a2);
            const ny = ey + absHR * Math.sin(a2);
            const largeArc = Math.abs(swAng) > Math.PI ? 1 : 0;
            const sweep = swAng >= 0 ? 1 : 0;
            dParts.push(`A ${fmt(rx)} ${fmt(ry)} 0 ${largeArc} ${sweep} ${fmt(nx * sx)} ${fmt(ny * sy)}`);
            cx = nx;
            cy = ny;
          }
          break;
        }
        case 'Q': {
          const x1 = resolveArg(cmd[1], vars);
          const y1 = resolveArg(cmd[2], vars);
          const x2 = resolveArg(cmd[3], vars);
          const y2 = resolveArg(cmd[4], vars);
          dParts.push(`Q ${fmt(x1 * sx)} ${fmt(y1 * sy)} ${fmt(x2 * sx)} ${fmt(y2 * sy)}`);
          cx = x2;
          cy = y2;
          break;
        }
        case 'C': {
          const x1 = resolveArg(cmd[1], vars);
          const y1 = resolveArg(cmd[2], vars);
          const x2 = resolveArg(cmd[3], vars);
          const y2 = resolveArg(cmd[4], vars);
          const x3 = resolveArg(cmd[5], vars);
          const y3 = resolveArg(cmd[6], vars);
          dParts.push(
            `C ${fmt(x1 * sx)} ${fmt(y1 * sy)} ${fmt(x2 * sx)} ${fmt(y2 * sy)} ${fmt(x3 * sx)} ${fmt(y3 * sy)}`,
          );
          cx = x3;
          cy = y3;
          break;
        }
        case 'Z': {
          dParts.push('Z');
          cx = sx0;
          cy = sy0;
          break;
        }
      }
    }

    const d = dParts.join(' ');
    if (!d) continue;
    const shade: ShapeSvgPathSegment['shade'] =
      p.fill === 'darken' || p.fill === 'darkenLess'
        ? 'darken'
        : p.fill === 'lighten' || p.fill === 'lightenLess'
          ? 'lighten'
          : undefined;
    paths.push({
      d,
      ...(p.fill === 'none' ? { noFill: true } : {}),
      ...(p.stroke === false ? { noStroke: true } : {}),
      ...(shade ? { shade } : {}),
    });
  }

  let textInsets: ShapeSvgGeometry['textInsets'];
  if (def.rect) {
    const rl = resolveArg(def.rect.l, vars);
    const rt = resolveArg(def.rect.t, vars);
    const rr = resolveArg(def.rect.r, vars);
    const rb = resolveArg(def.rect.b, vars);
    textInsets = {
      top: clamp(rt, 0, h * 0.45),
      left: clamp(rl, 0, w * 0.45),
      right: clamp(w - rr, 0, w * 0.45),
      bottom: clamp(h - rb, 0, h * 0.45),
    };
  }

  return {
    paths,
    ...(textInsets ? { textInsets } : {}),
  };
}

export function getEcmaAdjustmentHandles(
  preset: string,
  width: number,
  height: number,
  adjustments?: Readonly<Record<string, number>>,
): ShapeAdjustmentHandle[] | undefined {
  const def = ecma376Presets[normalizePresetName(preset)];
  if (!def) return undefined;
  if (!def.ah || def.ah.length === 0) return [];
  const w = Math.max(1, width);
  const h = Math.max(1, height);
  const vars = evaluatePresetVars(def, w, h, adjustments);
  const out: ShapeAdjustmentHandle[] = [];
  for (const ah of def.ah) {
    const ref = handlePrimaryRef(ah);
    if (!ref) continue;
    const key = toNormalizedAdjKey(ref);
    const x = resolveArg(ah.x, vars);
    const y = resolveArg(ah.y, vars);
    const mode: ShapeAdjustmentHandle['mode'] =
      ah.kind === 'polar'
        ? 'xy'
        : ah.gdRefX && ah.gdRefY
          ? 'xy'
          : ah.gdRefX
            ? 'x'
            : 'y';
    out.push({
      key,
      label: `Adjust ${key}`,
      x: clamp(x, -w * 0.5, w * 1.5),
      y: clamp(y, -h * 0.5, h * 1.5),
      mode,
    });
  }
  return out;
}

function solveGuideAxis(
  def: EcmaPresetDef,
  w: number,
  h: number,
  adjustments: Readonly<Record<string, number>> | undefined,
  rawOverrides: Record<string, number>,
  ref: string,
  coordExpr: string,
  target: number,
  minExpr: string | undefined,
  maxExpr: string | undefined,
): number {
  const baseVars = evaluatePresetVars(def, w, h, adjustments, rawOverrides);
  let val = baseVars[ref] ?? 50_000;
  const lo = minExpr !== undefined ? resolveArg(minExpr, baseVars) : -10_000_000;
  const hi = maxExpr !== undefined ? resolveArg(maxExpr, baseVars) : 10_000_000;
  const loBound = Math.min(lo, hi);
  const hiBound = Math.max(lo, hi);
  const eps = Math.max(10, Math.abs(hiBound - loBound) * 1e-4);

  for (let i = 0; i < 6; i++) {
    rawOverrides[ref] = val;
    const v0 = resolveArg(coordExpr, evaluatePresetVars(def, w, h, adjustments, rawOverrides));
    const err = v0 - target;
    if (Math.abs(err) < 0.05) break;
    rawOverrides[ref] = val + eps;
    const v1 = resolveArg(coordExpr, evaluatePresetVars(def, w, h, adjustments, rawOverrides));
    const deriv = (v1 - v0) / eps;
    if (!Number.isFinite(deriv) || Math.abs(deriv) < 1e-9) break;
    val = clamp(val - err / deriv, loBound, hiBound);
  }
  val = clamp(val, loBound, hiBound);
  rawOverrides[ref] = val;
  return val;
}

export function updateEcmaAdjustmentsFromPoint(
  preset: string,
  key: string,
  x: number,
  y: number,
  width: number,
  height: number,
  current?: Readonly<Record<string, number>>,
): Record<string, number> | undefined {
  const def = ecma376Presets[normalizePresetName(preset)];
  if (!def) return undefined;
  const w = Math.max(1, width);
  const h = Math.max(1, height);
  const next: Record<string, number> = { ...current };
  const handle = def.ah?.find(ah => {
    const ref = handlePrimaryRef(ah);
    return ref !== undefined && toNormalizedAdjKey(ref) === key;
  });
  if (!handle) return next;

  const rawOverrides: Record<string, number> = {};
  if (handle.kind === 'xy') {
    if (handle.gdRefX) {
      const val = solveGuideAxis(
        def, w, h, current, rawOverrides,
        handle.gdRefX, handle.x, x, handle.minX, handle.maxX,
      );
      next[toNormalizedAdjKey(handle.gdRefX)] = round4(val / 100_000);
    }
    if (handle.gdRefY) {
      const val = solveGuideAxis(
        def, w, h, current, rawOverrides,
        handle.gdRefY, handle.y, y, handle.minY, handle.maxY,
      );
      next[toNormalizedAdjKey(handle.gdRefY)] = round4(val / 100_000);
    }
    return next;
  }

  // Polar handle: compute angle & radius relative to the handle's center.
  const baseVars = evaluatePresetVars(def, w, h, current);
  const cx = resolveArg(handle.x, baseVars);
  const cy = resolveArg(handle.y, baseVars);
  const dx = x - cx;
  const dy = y - cy;
  if (handle.gdRefR) {
    const dist = Math.hypot(dx, dy);
    const lo = handle.minR !== undefined ? resolveArg(handle.minR, baseVars) : 0;
    const hi = handle.maxR !== undefined ? resolveArg(handle.maxR, baseVars) : 100_000;
    const rScale = Math.min(w, h) / 2;
    const rVal = rScale > 0 ? (dist / rScale) * 100_000 : 0;
    next[toNormalizedAdjKey(handle.gdRefR)] = round4(clamp(rVal, Math.min(lo, hi), Math.max(lo, hi)) / 100_000);
  }
  if (handle.gdRefAng) {
    let ang = Math.atan2(dy, dx) * RAD_TO_DEG60K;
    ang = ((ang % FULL_CIRCLE_60K) + FULL_CIRCLE_60K) % FULL_CIRCLE_60K;
    const lo = handle.minAng !== undefined ? resolveArg(handle.minAng, baseVars) : 0;
    const hi = handle.maxAng !== undefined ? resolveArg(handle.maxAng, baseVars) : FULL_CIRCLE_60K;
    next[toNormalizedAdjKey(handle.gdRefAng)] = round4(clamp(ang, Math.min(lo, hi), Math.max(lo, hi)) / 100_000);
  }
  return next;
}
