import type { FormulaExpression } from '../../core/formula-references';
import { error, finite, isError, isOmitted, type FormulaError, type Scalar } from '../formula-values';
import type { FunctionContext, FunctionSpec } from './types';

const SQRT2 = Math.SQRT2;
const LANCZOS = [
  0.99999999999980993,
  676.5203681218851,
  -1259.1392167224028,
  771.32342877765313,
  -176.61502916214059,
  12.507343278686905,
  -0.13857109526572012,
  9.9843695780195716e-6,
  1.5056327351493116e-7,
];

function erfSeries(x: number): number {
  let term = x;
  let sum = x;
  const x2 = x * x;
  for (let n = 1; n < 200; n++) {
    term *= -x2 / n;
    sum += term / (2 * n + 1);
    if (Math.abs(term) <= Math.abs(sum) * 1e-17) break;
  }
  return (2 / Math.sqrt(Math.PI)) * sum;
}

function erfcContinued(x: number): number {
  const tiny = 1e-30;
  let f = x;
  let c = f;
  let d = 0;
  for (let n = 1; n < 200; n++) {
    const a = n / 2;
    d = x + a * d;
    if (Math.abs(d) < tiny) d = tiny;
    c = x + a / c;
    if (Math.abs(c) < tiny) c = tiny;
    d = 1 / d;
    const delta = c * d;
    f *= delta;
    if (Math.abs(delta - 1) < 1e-15) break;
  }
  return Math.exp(-x * x) / (Math.sqrt(Math.PI) * f);
}

function erfc(x: number): number {
  if (x === 0) return 1;
  if (x > 0) return x < 1.5 ? 1 - erfSeries(x) : erfcContinued(x);
  return 2 - erfc(-x);
}

/** Natural log of the gamma function for positive z. */
export function logGamma(z: number): number {
  if (z < 0.5) return Math.log(Math.PI / Math.sin(Math.PI * z)) - logGamma(1 - z);
  z -= 1;
  let x = LANCZOS[0]!;
  for (let i = 1; i < LANCZOS.length; i++) x += LANCZOS[i]! / (z + i);
  const t = z + 7.5;
  return 0.5 * Math.log(2 * Math.PI) + (z + 0.5) * Math.log(t) - t + Math.log(x);
}

function gammaValue(z: number): number {
  if (!Number.isFinite(z) || (z <= 0 && Number.isInteger(z))) return Number.NaN;
  if (z > 0 && Number.isInteger(z) && z <= 170) {
    let value = 1;
    for (let i = 2; i < z; i++) value *= i;
    return value;
  }
  if (z < 0.5) {
    const s = Math.sin(Math.PI * z);
    if (s === 0) return Number.NaN;
    return Math.PI / (s * gammaValue(1 - z));
  }
  return Math.exp(logGamma(z));
}

function logBeta(a: number, b: number): number {
  return logGamma(a) + logGamma(b) - logGamma(a + b);
}

/** Regularized lower incomplete gamma P(a, x). */
export function gammaP(a: number, x: number): number {
  if (!(a > 0) || x < 0) return Number.NaN;
  if (x === 0) return 0;
  const logPrefix = -x + a * Math.log(x) - logGamma(a);
  if (x < a + 1) {
    let ap = a;
    let sum = 1 / a;
    let del = sum;
    for (let n = 1; n <= 400; n++) {
      ap += 1;
      del *= x / ap;
      sum += del;
      if (Math.abs(del) < Math.abs(sum) * 1e-15) break;
    }
    return Math.exp(logPrefix) * sum;
  }
  const tiny = 1e-30;
  let b = x + 1 - a;
  let c = 1 / tiny;
  let d = 1 / b;
  let h = d;
  for (let i = 1; i <= 400; i++) {
    const an = -i * (i - a);
    b += 2;
    d = an * d + b;
    if (Math.abs(d) < tiny) d = tiny;
    c = b + an / c;
    if (Math.abs(c) < tiny) c = tiny;
    d = 1 / d;
    const delta = d * c;
    h *= delta;
    if (Math.abs(delta - 1) < 1e-15) break;
  }
  return 1 - Math.exp(logPrefix) * h;
}

export function gammaQ(a: number, x: number): number {
  const p = gammaP(a, x);
  return Number.isFinite(p) ? 1 - p : Number.NaN;
}

/** Regularized incomplete beta I_x(a, b). */
export function betaI(a: number, b: number, x: number): number {
  if (!(a > 0) || !(b > 0)) return Number.NaN;
  if (x <= 0) return 0;
  if (x >= 1) return 1;
  const bt = Math.exp(-logBeta(a, b) + a * Math.log(x) + b * Math.log(1 - x));
  const cont = (aa: number, bb: number, xx: number): number => {
    const qab = aa + bb;
    const qap = aa + 1;
    const qam = aa - 1;
    const tiny = 1e-30;
    let c = 1;
    let d = 1 - qab * xx / qap;
    if (Math.abs(d) < tiny) d = tiny;
    d = 1 / d;
    let h = d;
    for (let m = 1; m <= 300; m++) {
      const m2 = 2 * m;
      let aaTerm = m * (bb - m) * xx / ((qam + m2) * (aa + m2));
      d = 1 + aaTerm * d;
      if (Math.abs(d) < tiny) d = tiny;
      c = 1 + aaTerm / c;
      if (Math.abs(c) < tiny) c = tiny;
      d = 1 / d;
      h *= d * c;
      aaTerm = -(aa + m) * (qab + m) * xx / ((aa + m2) * (qap + m2));
      d = 1 + aaTerm * d;
      if (Math.abs(d) < tiny) d = tiny;
      c = 1 + aaTerm / c;
      if (Math.abs(c) < tiny) c = tiny;
      d = 1 / d;
      const del = d * c;
      h *= del;
      if (Math.abs(del - 1) < 1e-14) break;
    }
    return h;
  };
  if (x < (a + 1) / (a + b + 2)) return bt * cont(a, b, x) / a;
  return 1 - bt * cont(b, a, 1 - x) / b;
}

export function normSPdf(z: number): number {
  return Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI);
}

export function normSCdf(z: number): number {
  if (z > 38) return 1;
  if (z < -38) return 0;
  return 0.5 * erfc(-z / SQRT2);
}

function acklamInv(p: number): number {
  const a = [-3.969683028665376e+01, 2.209460984245205e+02, -2.759285104469687e+02, 1.383577518672690e+02, -3.066479806614716e+01, 2.506628277459239e+00];
  const b = [-5.447609879822406e+01, 1.615858368580409e+02, -1.556989798598866e+02, 6.680131188771972e+01, -1.328068155288572e+01];
  const c = [-7.784894002430293e-03, -3.223964580411365e-01, -2.400758277161838e+00, -2.549732539343734e+00, 4.374664141464968e+00, 2.938163982698783e+00];
  const d = [7.784695709041462e-03, 3.224671290700398e-01, 2.445134137142996e+00, 3.754408661907416e+00];
  const plow = 0.02425;
  if (p < plow) {
    const q = Math.sqrt(-2 * Math.log(p));
    return (((((c[0]! * q + c[1]!) * q + c[2]!) * q + c[3]!) * q + c[4]!) * q + c[5]!) /
      ((((d[0]! * q + d[1]!) * q + d[2]!) * q + d[3]!) * q + 1);
  }
  if (p > 1 - plow) {
    const q = Math.sqrt(-2 * Math.log(1 - p));
    return -(((((c[0]! * q + c[1]!) * q + c[2]!) * q + c[3]!) * q + c[4]!) * q + c[5]!) /
      ((((d[0]! * q + d[1]!) * q + d[2]!) * q + d[3]!) * q + 1);
  }
  const q = p - 0.5;
  const r = q * q;
  return (((((a[0]! * r + a[1]!) * r + a[2]!) * r + a[3]!) * r + a[4]!) * r + a[5]!) * q /
    (((((b[0]! * r + b[1]!) * r + b[2]!) * r + b[3]!) * r + b[4]!) * r + 1);
}

export function normSInv(p: number): number {
  if (!(p > 0) || !(p < 1)) return Number.NaN;
  let x = acklamInv(p);
  for (let i = 0; i < 3; i++) {
    const pdf = normSPdf(x);
    if (!(pdf > 0)) break;
    const u = (normSCdf(x) - p) / pdf;
    const next = x - u / (1 + 0.5 * x * u);
    if (!Number.isFinite(next) || Math.abs(next - x) <= 1e-14 * (1 + Math.abs(x))) break;
    x = next;
  }
  return x;
}

function invGammaP(shape: number, p: number): number {
  if (!(p > 0) || !(p < 1) || !(shape > 0)) return Number.NaN;
  let hi = Math.max(shape, 1);
  while (gammaP(shape, hi) < p && hi < 1e150) hi *= 2;
  let lo = 0;
  let x = shape > 1 ? shape * Math.pow(1 - 1 / (9 * shape) + normSInv(p) * Math.sqrt(1 / (9 * shape)), 3) : hi / 2;
  if (!(x > lo) || !(x < hi) || !Number.isFinite(x)) x = (lo + hi) / 2;
  for (let i = 0; i < 80; i++) {
    const cdf = gammaP(shape, x);
    const pdf = Math.exp(-x + (shape - 1) * Math.log(x) - logGamma(shape));
    if (Math.abs(cdf - p) <= 1e-14 * Math.min(p, 1 - p)) return x;
    if (cdf < p) lo = x;
    else hi = x;
    if (pdf > 0 && Number.isFinite(pdf)) {
      const step = (cdf - p) / pdf;
      const trial = x - step;
      if (trial > lo && trial < hi) {
        x = trial;
        continue;
      }
    }
    x = (lo + hi) / 2;
  }
  return x;
}

function invBeta(p: number, a: number, b: number): number {
  if (!(p > 0) || !(p < 1)) return p <= 0 ? 0 : 1;
  let lo = 0;
  let hi = 1;
  let x = a / (a + b);
  for (let i = 0; i < 80; i++) {
    const cdf = betaI(a, b, x);
    if (Math.abs(cdf - p) <= 1e-14 * Math.min(p, 1 - p)) return x;
    if (cdf < p) lo = x;
    else hi = x;
    const logPdf = -logBeta(a, b) + (a - 1) * Math.log(x) + (b - 1) * Math.log(1 - x);
    const pdf = Math.exp(logPdf);
    if (pdf > 0 && Number.isFinite(pdf)) {
      const trial = x - (cdf - p) / pdf;
      if (trial > lo && trial < hi) {
        x = trial;
        continue;
      }
    }
    x = (lo + hi) / 2;
  }
  return x;
}

export function studentCdf(t: number, df: number): number {
  if (!(df > 0)) return Number.NaN;
  const x = df / (df + t * t);
  const tail = 0.5 * betaI(df / 2, 0.5, x);
  return t >= 0 ? 1 - tail : tail;
}

export function studentInv(p: number, df: number): number {
  if (!(p > 0) || !(p < 1) || !(df > 0)) return Number.NaN;
  if (p === 0.5) return 0;
  const twoTail = 2 * Math.min(p, 1 - p);
  const bx = invBeta(twoTail, df / 2, 0.5);
  const mag = Math.sqrt(df * (1 - bx) / bx);
  return p < 0.5 ? -mag : mag;
}

export function chi2Cdf(x: number, df: number): number {
  if (x < 0 || !(df > 0)) return Number.NaN;
  return gammaP(df / 2, x / 2);
}

export function fCdf(x: number, df1: number, df2: number): number {
  if (x < 0 || !(df1 > 0) || !(df2 > 0)) return Number.NaN;
  if (x === 0) return 0;
  return betaI(df1 / 2, df2 / 2, (df1 * x) / (df1 * x + df2));
}

function logChoose(n: number, k: number): number {
  if (k < 0 || k > n) return Number.NEGATIVE_INFINITY;
  return logGamma(n + 1) - logGamma(k + 1) - logGamma(n - k + 1);
}

function num(expr: FormulaExpression, ctx: FunctionContext): number | FormulaError {
  const value = ctx.evaluate(expr);
  if (isOmitted(value)) return 0;
  const scalar = ctx.scalar(value);
  if (isError(scalar)) return scalar;
  const parsed = ctx.number(scalar);
  return Number.isFinite(parsed) ? parsed : error('#VALUE!');
}

function flag(expr: FormulaExpression, ctx: FunctionContext): boolean | FormulaError {
  const value = ctx.evaluate(expr);
  if (isOmitted(value)) return false;
  const scalar = ctx.scalar(value);
  if (isError(scalar)) return scalar;
  if (typeof scalar === 'boolean') return scalar;
  if (typeof scalar === 'string' && /^(?:TRUE|FALSE)$/iu.test(scalar.trim())) return scalar.trim().toUpperCase() === 'TRUE';
  const parsed = ctx.number(scalar);
  return Number.isFinite(parsed) ? parsed !== 0 : error('#VALUE!');
}

function optionalNum(args: readonly FormulaExpression[], index: number, ctx: FunctionContext, fallback: number): number | FormulaError {
  if (index >= args.length) return fallback;
  const value = ctx.evaluate(args[index]!);
  if (isOmitted(value)) return fallback;
  const scalar = ctx.scalar(value);
  if (isError(scalar)) return scalar;
  const parsed = ctx.number(scalar);
  return Number.isFinite(parsed) ? parsed : error('#VALUE!');
}

function ints(value: number): number {
  return Math.trunc(value);
}

function out(value: number): Scalar {
  return Number.isFinite(value) ? finite(value) : error('#NUM!');
}

function probUnit(p: number): boolean {
  return p > 0 && p < 1;
}

function spec(name: string, parameters: readonly string[], minArgs: number, evaluate: FunctionSpec['evaluate']): FunctionSpec {
  return { name, category: 'statistical', minArgs, maxArgs: parameters.length, signature: [parameters], evaluate };
}

export const distributionFunctions: readonly FunctionSpec[] = [
  spec('NORM.DIST', ['x', 'mean', 'standard_dev', 'cumulative'], 4, (args, ctx) => {
    if (args.length !== 4) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const mean = num(args[1]!, ctx);
    const sd = num(args[2]!, ctx);
    const cumulative = flag(args[3]!, ctx);
    if (isError(x)) return x;
    if (isError(mean)) return mean;
    if (isError(sd)) return sd;
    if (isError(cumulative)) return cumulative;
    if (!(sd > 0)) return error('#NUM!');
    const z = (x - mean) / sd;
    return out(cumulative ? normSCdf(z) : normSPdf(z) / sd);
  }),
  spec('NORM.INV', ['probability', 'mean', 'standard_dev'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const p = num(args[0]!, ctx);
    const mean = num(args[1]!, ctx);
    const sd = num(args[2]!, ctx);
    if (isError(p)) return p;
    if (isError(mean)) return mean;
    if (isError(sd)) return sd;
    if (!probUnit(p) || !(sd > 0)) return error('#NUM!');
    return out(mean + sd * normSInv(p));
  }),
  spec('NORM.S.DIST', ['z', 'cumulative'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const z = num(args[0]!, ctx);
    const cumulative = flag(args[1]!, ctx);
    if (isError(z)) return z;
    if (isError(cumulative)) return cumulative;
    return out(cumulative ? normSCdf(z) : normSPdf(z));
  }),
  spec('NORM.S.INV', ['probability'], 1, (args, ctx) => {
    if (args.length !== 1) return error('#VALUE!');
    const p = num(args[0]!, ctx);
    if (isError(p)) return p;
    if (!probUnit(p)) return error('#NUM!');
    return out(normSInv(p));
  }),
  spec('T.DIST', ['x', 'deg_freedom', 'cumulative'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const df = num(args[1]!, ctx);
    const cumulative = flag(args[2]!, ctx);
    if (isError(x)) return x;
    if (isError(df)) return df;
    if (isError(cumulative)) return cumulative;
    const freedom = ints(df);
    if (freedom < 1) return error('#NUM!');
    if (!cumulative) {
      return out(Math.exp(logGamma((freedom + 1) / 2) - logGamma(freedom / 2) - 0.5 * Math.log(freedom * Math.PI) - ((freedom + 1) / 2) * Math.log(1 + x * x / freedom)));
    }
    return out(studentCdf(x, freedom));
  }),
  spec('T.DIST.2T', ['x', 'deg_freedom'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const df = num(args[1]!, ctx);
    if (isError(x)) return x;
    if (isError(df)) return df;
    const freedom = ints(df);
    if (x < 0 || freedom < 1) return error('#NUM!');
    return out(2 * (1 - studentCdf(x, freedom)));
  }),
  spec('T.DIST.RT', ['x', 'deg_freedom'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const df = num(args[1]!, ctx);
    if (isError(x)) return x;
    if (isError(df)) return df;
    const freedom = ints(df);
    if (freedom < 1) return error('#NUM!');
    return out(1 - studentCdf(x, freedom));
  }),
  spec('T.INV', ['probability', 'deg_freedom'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const p = num(args[0]!, ctx);
    const df = num(args[1]!, ctx);
    if (isError(p)) return p;
    if (isError(df)) return df;
    const freedom = ints(df);
    if (!probUnit(p) || freedom < 1) return error('#NUM!');
    return out(studentInv(p, freedom));
  }),
  spec('T.INV.2T', ['probability', 'deg_freedom'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const p = num(args[0]!, ctx);
    const df = num(args[1]!, ctx);
    if (isError(p)) return p;
    if (isError(df)) return df;
    const freedom = ints(df);
    if (p <= 0 || p > 1 || freedom < 1) return error('#NUM!');
    if (p === 1) return 0;
    return out(studentInv(1 - p / 2, freedom));
  }),
  spec('CHISQ.DIST', ['x', 'deg_freedom', 'cumulative'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const df = num(args[1]!, ctx);
    const cumulative = flag(args[2]!, ctx);
    if (isError(x)) return x;
    if (isError(df)) return df;
    if (isError(cumulative)) return cumulative;
    const freedom = ints(df);
    if (x < 0 || freedom < 1) return error('#NUM!');
    if (cumulative) return out(chi2Cdf(x, freedom));
    const k = freedom / 2;
    if (x === 0) return freedom === 2 ? 0.5 : freedom < 2 ? error('#NUM!') : 0;
    return out(Math.exp(-x / 2 + (k - 1) * Math.log(x) - k * Math.log(2) - logGamma(k)));
  }),
  spec('CHISQ.DIST.RT', ['x', 'deg_freedom'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const df = num(args[1]!, ctx);
    if (isError(x)) return x;
    if (isError(df)) return df;
    const freedom = ints(df);
    if (x < 0 || freedom < 1) return error('#NUM!');
    return out(1 - chi2Cdf(x, freedom));
  }),
  spec('CHISQ.INV', ['probability', 'deg_freedom'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const p = num(args[0]!, ctx);
    const df = num(args[1]!, ctx);
    if (isError(p)) return p;
    if (isError(df)) return df;
    const freedom = ints(df);
    if (p < 0 || p >= 1 || freedom < 1) return error('#NUM!');
    if (p === 0) return 0;
    return out(2 * invGammaP(freedom / 2, p));
  }),
  spec('CHISQ.INV.RT', ['probability', 'deg_freedom'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const p = num(args[0]!, ctx);
    const df = num(args[1]!, ctx);
    if (isError(p)) return p;
    if (isError(df)) return df;
    const freedom = ints(df);
    if (p <= 0 || p > 1 || freedom < 1) return error('#NUM!');
    if (p === 1) return 0;
    return out(2 * invGammaP(freedom / 2, 1 - p));
  }),
  spec('F.DIST', ['x', 'deg_freedom1', 'deg_freedom2', 'cumulative'], 4, (args, ctx) => {
    if (args.length !== 4) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const df1 = num(args[1]!, ctx);
    const df2 = num(args[2]!, ctx);
    const cumulative = flag(args[3]!, ctx);
    if (isError(x)) return x;
    if (isError(df1)) return df1;
    if (isError(df2)) return df2;
    if (isError(cumulative)) return cumulative;
    const d1 = ints(df1);
    const d2 = ints(df2);
    if (x < 0 || d1 < 1 || d2 < 1) return error('#NUM!');
    if (cumulative) return out(fCdf(x, d1, d2));
    if (x === 0) return d1 < 2 ? error('#NUM!') : d1 === 2 ? out(1) : 0;
    const logPdf = (d1 / 2) * Math.log(d1 / d2) + (d1 / 2 - 1) * Math.log(x) - logBeta(d1 / 2, d2 / 2) - ((d1 + d2) / 2) * Math.log(1 + (d1 / d2) * x);
    return out(Math.exp(logPdf));
  }),
  spec('F.DIST.RT', ['x', 'deg_freedom1', 'deg_freedom2'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const df1 = num(args[1]!, ctx);
    const df2 = num(args[2]!, ctx);
    if (isError(x)) return x;
    if (isError(df1)) return df1;
    if (isError(df2)) return df2;
    const d1 = ints(df1);
    const d2 = ints(df2);
    if (x < 0 || d1 < 1 || d2 < 1) return error('#NUM!');
    return out(1 - fCdf(x, d1, d2));
  }),
  spec('F.INV', ['probability', 'deg_freedom1', 'deg_freedom2'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const p = num(args[0]!, ctx);
    const df1 = num(args[1]!, ctx);
    const df2 = num(args[2]!, ctx);
    if (isError(p)) return p;
    if (isError(df1)) return df1;
    if (isError(df2)) return df2;
    const d1 = ints(df1);
    const d2 = ints(df2);
    if (p < 0 || p >= 1 || d1 < 1 || d2 < 1) return error('#NUM!');
    if (p === 0) return 0;
    const bx = invBeta(p, d1 / 2, d2 / 2);
    return out((d2 * bx) / (d1 * (1 - bx)));
  }),
  spec('F.INV.RT', ['probability', 'deg_freedom1', 'deg_freedom2'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const p = num(args[0]!, ctx);
    const df1 = num(args[1]!, ctx);
    const df2 = num(args[2]!, ctx);
    if (isError(p)) return p;
    if (isError(df1)) return df1;
    if (isError(df2)) return df2;
    const d1 = ints(df1);
    const d2 = ints(df2);
    if (p <= 0 || p > 1 || d1 < 1 || d2 < 1) return error('#NUM!');
    if (p === 1) return 0;
    const bx = invBeta(1 - p, d1 / 2, d2 / 2);
    return out((d2 * bx) / (d1 * (1 - bx)));
  }),
  spec('BETA.DIST', ['x', 'alpha', 'beta', 'cumulative', '[A]', '[B]'], 4, (args, ctx) => {
    if (args.length < 4 || args.length > 6) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const alpha = num(args[1]!, ctx);
    const beta = num(args[2]!, ctx);
    const cumulative = flag(args[3]!, ctx);
    const lower = optionalNum(args, 4, ctx, 0);
    const upper = optionalNum(args, 5, ctx, 1);
    if (isError(x)) return x;
    if (isError(alpha)) return alpha;
    if (isError(beta)) return beta;
    if (isError(cumulative)) return cumulative;
    if (isError(lower)) return lower;
    if (isError(upper)) return upper;
    if (!(alpha > 0) || !(beta > 0) || !(upper > lower) || x < lower || x > upper) return error('#NUM!');
    const scaled = (x - lower) / (upper - lower);
    if (cumulative) return out(betaI(alpha, beta, scaled));
    if (scaled === 0) return alpha < 1 ? error('#NUM!') : alpha === 1 ? out(beta / (upper - lower)) : 0;
    if (scaled === 1) return beta < 1 ? error('#NUM!') : beta === 1 ? out(alpha / (upper - lower)) : 0;
    const logPdf = -Math.log(upper - lower) - logBeta(alpha, beta) + (alpha - 1) * Math.log(scaled) + (beta - 1) * Math.log(1 - scaled);
    return out(Math.exp(logPdf));
  }),
  spec('BETA.INV', ['probability', 'alpha', 'beta', '[A]', '[B]'], 3, (args, ctx) => {
    if (args.length < 3 || args.length > 5) return error('#VALUE!');
    const p = num(args[0]!, ctx);
    const alpha = num(args[1]!, ctx);
    const beta = num(args[2]!, ctx);
    const lower = optionalNum(args, 3, ctx, 0);
    const upper = optionalNum(args, 4, ctx, 1);
    if (isError(p)) return p;
    if (isError(alpha)) return alpha;
    if (isError(beta)) return beta;
    if (isError(lower)) return lower;
    if (isError(upper)) return upper;
    if (!probUnit(p) || !(alpha > 0) || !(beta > 0) || !(upper > lower)) return error('#NUM!');
    return out(lower + invBeta(p, alpha, beta) * (upper - lower));
  }),
  spec('GAMMA', ['number'], 1, (args, ctx) => {
    if (args.length !== 1) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    if (isError(x)) return x;
    return out(gammaValue(x));
  }),
  spec('GAMMA.DIST', ['x', 'alpha', 'beta', 'cumulative'], 4, (args, ctx) => {
    if (args.length !== 4) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const alpha = num(args[1]!, ctx);
    const beta = num(args[2]!, ctx);
    const cumulative = flag(args[3]!, ctx);
    if (isError(x)) return x;
    if (isError(alpha)) return alpha;
    if (isError(beta)) return beta;
    if (isError(cumulative)) return cumulative;
    if (x < 0 || !(alpha > 0) || !(beta > 0)) return error('#NUM!');
    if (cumulative) return out(gammaP(alpha, x / beta));
    if (x === 0) return alpha < 1 ? error('#NUM!') : alpha === 1 ? out(1 / beta) : 0;
    return out(Math.exp(-x / beta - logGamma(alpha) - alpha * Math.log(beta) + (alpha - 1) * Math.log(x)));
  }),
  spec('GAMMA.INV', ['probability', 'alpha', 'beta'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const p = num(args[0]!, ctx);
    const alpha = num(args[1]!, ctx);
    const beta = num(args[2]!, ctx);
    if (isError(p)) return p;
    if (isError(alpha)) return alpha;
    if (isError(beta)) return beta;
    if (p < 0 || p >= 1 || !(alpha > 0) || !(beta > 0)) return error('#NUM!');
    if (p === 0) return 0;
    return out(beta * invGammaP(alpha, p));
  }),
  spec('GAMMALN', ['x'], 1, (args, ctx) => {
    if (args.length !== 1) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    if (isError(x)) return x;
    if (!(x > 0)) return error('#NUM!');
    return out(logGamma(x));
  }),
  spec('GAMMALN.PRECISE', ['x'], 1, (args, ctx) => {
    if (args.length !== 1) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    if (isError(x)) return x;
    if (!(x > 0)) return error('#NUM!');
    return out(logGamma(x));
  }),
  spec('GAUSS', ['z'], 1, (args, ctx) => {
    if (args.length !== 1) return error('#VALUE!');
    const z = num(args[0]!, ctx);
    if (isError(z)) return z;
    return out(normSCdf(z) - 0.5);
  }),
  spec('PHI', ['x'], 1, (args, ctx) => {
    if (args.length !== 1) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    if (isError(x)) return x;
    return out(normSPdf(x));
  }),
  spec('EXPON.DIST', ['x', 'lambda', 'cumulative'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const lambda = num(args[1]!, ctx);
    const cumulative = flag(args[2]!, ctx);
    if (isError(x)) return x;
    if (isError(lambda)) return lambda;
    if (isError(cumulative)) return cumulative;
    if (x < 0 || !(lambda > 0)) return error('#NUM!');
    return out(cumulative ? 1 - Math.exp(-lambda * x) : lambda * Math.exp(-lambda * x));
  }),
  spec('WEIBULL.DIST', ['x', 'alpha', 'beta', 'cumulative'], 4, (args, ctx) => {
    if (args.length !== 4) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const alpha = num(args[1]!, ctx);
    const beta = num(args[2]!, ctx);
    const cumulative = flag(args[3]!, ctx);
    if (isError(x)) return x;
    if (isError(alpha)) return alpha;
    if (isError(beta)) return beta;
    if (isError(cumulative)) return cumulative;
    if (x < 0 || !(alpha > 0) || !(beta > 0)) return error('#NUM!');
    const ratio = x / beta;
    if (cumulative) return out(1 - Math.exp(-Math.pow(ratio, alpha)));
    return out((alpha / beta) * Math.pow(ratio, alpha - 1) * Math.exp(-Math.pow(ratio, alpha)));
  }),
  spec('LOGNORM.DIST', ['x', 'mean', 'standard_dev', 'cumulative'], 4, (args, ctx) => {
    if (args.length !== 4) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const mean = num(args[1]!, ctx);
    const sd = num(args[2]!, ctx);
    const cumulative = flag(args[3]!, ctx);
    if (isError(x)) return x;
    if (isError(mean)) return mean;
    if (isError(sd)) return sd;
    if (isError(cumulative)) return cumulative;
    if (!(x > 0) || !(sd > 0)) return error('#NUM!');
    const z = (Math.log(x) - mean) / sd;
    return out(cumulative ? normSCdf(z) : normSPdf(z) / (x * sd));
  }),
  spec('LOGNORM.INV', ['probability', 'mean', 'standard_dev'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const p = num(args[0]!, ctx);
    const mean = num(args[1]!, ctx);
    const sd = num(args[2]!, ctx);
    if (isError(p)) return p;
    if (isError(mean)) return mean;
    if (isError(sd)) return sd;
    if (!probUnit(p) || !(sd > 0)) return error('#NUM!');
    return out(Math.exp(mean + sd * normSInv(p)));
  }),
  spec('BINOM.DIST', ['number_s', 'trials', 'probability_s', 'cumulative'], 4, (args, ctx) => {
    if (args.length !== 4) return error('#VALUE!');
    const successes = num(args[0]!, ctx);
    const trials = num(args[1]!, ctx);
    const probability = num(args[2]!, ctx);
    const cumulative = flag(args[3]!, ctx);
    if (isError(successes)) return successes;
    if (isError(trials)) return trials;
    if (isError(probability)) return probability;
    if (isError(cumulative)) return cumulative;
    const k = ints(successes);
    const n = ints(trials);
    if (k < 0 || n < 0 || k > n || probability < 0 || probability > 1) return error('#NUM!');
    if (!cumulative) return out(binomialPmf(k, n, probability));
    if (k === n) return 1;
    return out(betaI(n - k, k + 1, 1 - probability));
  }),
  spec('BINOM.DIST.RANGE', ['trials', 'probability_s', 'number_s', '[number_s2]'], 3, (args, ctx) => {
    if (args.length < 3 || args.length > 4) return error('#VALUE!');
    const trials = num(args[0]!, ctx);
    const probability = num(args[1]!, ctx);
    const from = num(args[2]!, ctx);
    const to = optionalNum(args, 3, ctx, Number.NaN);
    if (isError(trials)) return trials;
    if (isError(probability)) return probability;
    if (isError(from)) return from;
    if (isError(to)) return to;
    const n = ints(trials);
    let lo = ints(from);
    let hi = Number.isNaN(to) ? lo : ints(to);
    if (n < 0 || probability < 0 || probability > 1 || lo < 0 || hi < lo || lo > n) return error('#NUM!');
    hi = Math.min(hi, n);
    let sum = 0;
    for (let k = lo; k <= hi; k++) sum += binomialPmf(k, n, probability);
    return out(sum);
  }),
  spec('BINOM.INV', ['trials', 'probability_s', 'alpha'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const trials = num(args[0]!, ctx);
    const probability = num(args[1]!, ctx);
    const alpha = num(args[2]!, ctx);
    if (isError(trials)) return trials;
    if (isError(probability)) return probability;
    if (isError(alpha)) return alpha;
    const n = ints(trials);
    if (n < 0 || probability <= 0 || probability >= 1 || alpha <= 0 || alpha >= 1) return error('#NUM!');
    let lo = 0;
    let hi = n;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      const cdf = mid === n ? 1 : betaI(n - mid, mid + 1, 1 - probability);
      if (cdf >= alpha) hi = mid;
      else lo = mid + 1;
    }
    return lo;
  }),
  spec('NEGBINOM.DIST', ['number_f', 'number_s', 'probability_s', 'cumulative'], 4, (args, ctx) => {
    if (args.length !== 4) return error('#VALUE!');
    const failures = num(args[0]!, ctx);
    const successes = num(args[1]!, ctx);
    const probability = num(args[2]!, ctx);
    const cumulative = flag(args[3]!, ctx);
    if (isError(failures)) return failures;
    if (isError(successes)) return successes;
    if (isError(probability)) return probability;
    if (isError(cumulative)) return cumulative;
    const f = ints(failures);
    const s = ints(successes);
    if (f < 0 || s < 1 || probability <= 0 || probability > 1) return error('#NUM!');
    if (probability === 1) return cumulative ? 1 : (f === 0 ? 1 : 0);
    if (!cumulative) return out(Math.exp(logChoose(f + s - 1, f) + s * Math.log(probability) + f * Math.log(1 - probability)));
    return out(betaI(s, f + 1, probability));
  }),
  spec('HYPGEOM.DIST', ['sample_s', 'number_sample', 'population_s', 'number_pop', 'cumulative'], 5, (args, ctx) => {
    if (args.length !== 5) return error('#VALUE!');
    const sampleS = num(args[0]!, ctx);
    const numberSample = num(args[1]!, ctx);
    const populationS = num(args[2]!, ctx);
    const numberPop = num(args[3]!, ctx);
    const cumulative = flag(args[4]!, ctx);
    if (isError(sampleS)) return sampleS;
    if (isError(numberSample)) return numberSample;
    if (isError(populationS)) return populationS;
    if (isError(numberPop)) return numberPop;
    if (isError(cumulative)) return cumulative;
    const k = ints(sampleS);
    const n = ints(numberSample);
    const K = ints(populationS);
    const N = ints(numberPop);
    if (k < 0 || n < 0 || K < 0 || N < 0 || n > N || K > N) return error('#NUM!');
    const lowest = Math.max(0, n - (N - K));
    const highest = Math.min(n, K);
    const pmf = (draw: number) => draw < lowest || draw > highest
      ? 0
      : Math.exp(logChoose(K, draw) + logChoose(N - K, n - draw) - logChoose(N, n));
    if (!cumulative) return out(pmf(k));
    if (k < lowest) return 0;
    let sum = 0;
    for (let i = lowest; i <= Math.min(k, highest); i++) sum += pmf(i);
    return out(sum);
  }),
  spec('POISSON.DIST', ['x', 'mean', 'cumulative'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const mean = num(args[1]!, ctx);
    const cumulative = flag(args[2]!, ctx);
    if (isError(x)) return x;
    if (isError(mean)) return mean;
    if (isError(cumulative)) return cumulative;
    const k = ints(x);
    if (k < 0 || mean < 0) return error('#NUM!');
    if (mean === 0) return cumulative ? 1 : (k === 0 ? 1 : 0);
    if (!cumulative) return out(Math.exp(-mean + k * Math.log(mean) - logGamma(k + 1)));
    return out(gammaQ(k + 1, mean));
  }),
];

function binomialPmf(k: number, n: number, p: number): number {
  if (p === 0) return k === 0 ? 1 : 0;
  if (p === 1) return k === n ? 1 : 0;
  return Math.exp(logChoose(n, k) + k * Math.log(p) + (n - k) * Math.log(1 - p));
}
