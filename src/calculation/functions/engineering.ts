import { generalNumber } from '../../core/formats/cell-format';
import {
  arrayValues, error, finite, isArray, isError, isOmitted, isRange,
  type FormulaError, type FormulaValue, type Scalar,
} from '../formula-values';
import type { FormulaExpression } from '../../core/formula-references';
import type { FunctionContext, FunctionSignature, FunctionSpec } from './types';

const single: FunctionSignature = [['number']];
const pair: FunctionSignature = [['number1', 'number2']];
const placed: FunctionSignature = [['number', '[places]']];

type Cx = { re: number; im: number; suffix: '' | 'i' | 'j' };

function arity(count: number, min: number, max: number): FormulaError | undefined {
  return count < min || count > max ? error('#VALUE!') : undefined;
}

function scalarNumber(value: Scalar, ctx: FunctionContext): number | FormulaError {
  if (isError(value)) return value;
  const n = ctx.number(value);
  if (Number.isNaN(n)) return error('#VALUE!');
  if (!Number.isFinite(n)) return error('#NUM!');
  return n;
}

const omitted = Symbol('omitted');

function readScalar(expr: FormulaExpression, ctx: FunctionContext): Scalar | typeof omitted | FormulaError {
  const value = ctx.evaluate(expr);
  if (isError(value)) return value;
  if (isOmitted(value)) return omitted;
  return ctx.scalar(value);
}

function readNumber(expr: FormulaExpression | undefined, ctx: FunctionContext): number | typeof omitted | FormulaError {
  if (!expr) return omitted;
  const value = readScalar(expr, ctx);
  if (value === omitted || isError(value)) return value;
  return scalarNumber(value, ctx);
}

function bitDigits(value: Scalar, ctx: FunctionContext): string | FormulaError {
  if (isError(value)) return value;
  if (typeof value === 'string') return value;
  const n = scalarNumber(value, ctx);
  if (isError(n)) return n;
  return ctx.text(n);
}

const bases = {
  bin: { radix: 2, bits: 10, digits: 10 },
  oct: { radix: 8, bits: 30, digits: 10 },
  hex: { radix: 16, bits: 40, digits: 10 },
} as const;

function parseRadix(text: string, kind: keyof typeof bases): bigint | FormulaError {
  const spec = bases[kind];
  const pattern = kind === 'bin' ? /^[01]+$/u : kind === 'oct' ? /^[0-7]+$/u : /^[0-9A-Fa-f]+$/u;
  if (!pattern.test(text) || text.length > spec.digits) return error('#NUM!');
  let n = 0n;
  for (const ch of text) n = n * BigInt(spec.radix) + BigInt(Number.parseInt(ch, spec.radix));
  const sign = 1n << BigInt(spec.bits - 1);
  if (text.length === spec.digits && n >= sign) n -= 1n << BigInt(spec.bits);
  return n;
}

function formatRadix(value: bigint, kind: keyof typeof bases, places: number | null, negative: boolean): string | FormulaError {
  const spec = bases[kind];
  let text = value.toString(spec.radix).toUpperCase();
  if (negative) text = text.padStart(spec.digits, '0');
  if (places !== null) {
    if (text.length > places) return error('#NUM!');
    text = text.padStart(places, '0');
  }
  return text;
}

function placesArg(expr: FormulaExpression | undefined, ctx: FunctionContext): number | null | FormulaError {
  const n = readNumber(expr, ctx);
  if (n === omitted) return null;
  if (isError(n)) return n;
  const places = Math.trunc(n);
  if (places < 1 || places > 10) return error('#NUM!');
  return places;
}

function convertBase(text: string, from: keyof typeof bases, to: keyof typeof bases, places: number | null): Scalar {
  const parsed = parseRadix(text, from);
  if (isError(parsed)) return parsed;
  if (to === from && places === null) {
    return from === 'hex' ? text.toUpperCase() : text;
  }
  const spec = bases[to];
  const min = -(1n << BigInt(spec.bits - 1));
  const max = (1n << BigInt(spec.bits - 1)) - 1n;
  if (parsed < min || parsed > max) return error('#NUM!');
  const negative = parsed < 0n;
  const stored = negative ? parsed + (1n << BigInt(spec.bits)) : parsed;
  const formatted = formatRadix(stored, to, negative ? null : places, negative);
  return isError(formatted) ? formatted : formatted;
}

function baseIn(name: string, from: keyof typeof bases, to: 'dec' | keyof typeof bases, args: readonly FormulaExpression[], ctx: FunctionContext): Scalar {
  const width = to === 'dec' ? 1 : 2;
  const bad = arity(args.length, 1, width);
  if (bad) return bad;
  const raw = readScalar(args[0]!, ctx);
  if (raw === omitted) return error('#NUM!');
  if (isError(raw)) return raw;
  const text = bitDigits(raw, ctx);
  if (isError(text)) return text;
  const places = to === 'dec' ? null : placesArg(args[1], ctx);
  if (isError(places)) return places;
  if (to === 'dec') {
    const parsed = parseRadix(text, from);
    if (isError(parsed)) return parsed;
    return finite(Number(parsed));
  }
  return convertBase(text, from, to, places);
}

function baseOut(to: keyof typeof bases, args: readonly FormulaExpression[], ctx: FunctionContext): Scalar {
  const bad = arity(args.length, 1, 2);
  if (bad) return bad;
  const n = readNumber(args[0], ctx);
  if (n === omitted) return error('#NUM!');
  if (isError(n)) return n;
  const places = placesArg(args[1], ctx);
  if (isError(places)) return places;
  const trunc = Math.trunc(n);
  const parsed = BigInt(trunc);
  const spec = bases[to];
  const min = -(1n << BigInt(spec.bits - 1));
  const max = (1n << BigInt(spec.bits - 1)) - 1n;
  if (parsed < min || parsed > max) return error('#NUM!');
  const negative = parsed < 0n;
  const stored = negative ? parsed + (1n << BigInt(spec.bits)) : parsed;
  return formatRadix(stored, to, negative ? null : places, negative);
}

const bitLimit = 1n << 48n;
const maxShift = 53;

function bitNumber(expr: FormulaExpression, ctx: FunctionContext): bigint | FormulaError {
  const n = readNumber(expr, ctx);
  if (n === omitted) return error('#NUM!');
  if (isError(n)) return n;
  const trunc = Math.trunc(n);
  if (trunc < 0 || trunc >= 2 ** 48) return error('#NUM!');
  return BigInt(trunc);
}

function shiftAmount(expr: FormulaExpression, ctx: FunctionContext): number | FormulaError {
  const n = readNumber(expr, ctx);
  if (n === omitted || isError(n)) return n === omitted ? error('#NUM!') : n;
  const shift = Math.trunc(n);
  if (Math.abs(shift) > maxShift) return error('#NUM!');
  return shift;
}

function finishBits(value: bigint): Scalar {
  if (value < 0n || value >= bitLimit) return error('#NUM!');
  return finite(Number(value));
}

const numberPattern = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u;

function parseComplexPart(raw: string, decimal: string): number | undefined {
  const normalized = decimal === ',' ? raw.replace(',', '.') : raw;
  if (!numberPattern.test(normalized)) return undefined;
  return Number(normalized);
}

function parseComplex(text: string, decimal = '.'): Cx | undefined {
  const suffixChar = text.at(-1)?.toLowerCase();
  const suffix = suffixChar === 'i' || suffixChar === 'j' ? suffixChar : '';
  const body = suffix ? text.slice(0, -1) : text;
  if (!suffix) {
    const re = parseComplexPart(body, decimal);
    return re === undefined ? undefined : { re, im: 0, suffix: '' };
  }
  if (body === '' || body === '+') return { re: 0, im: 1, suffix };
  if (body === '-') return { re: 0, im: -1, suffix };
  let split = -1;
  for (let i = 1; i < body.length; i++) {
    const ch = body[i];
    if ((ch === '+' || ch === '-') && body[i - 1] !== 'e' && body[i - 1] !== 'E') split = i;
  }
  if (split < 0) {
    const im = parseComplexPart(body, decimal);
    return im === undefined ? undefined : { re: 0, im, suffix };
  }
  const real = body.slice(0, split);
  const imag = body.slice(split);
  const re = parseComplexPart(real, decimal);
  if (re === undefined) return undefined;
  if (imag === '+' || imag === '-') return { re, im: imag === '+' ? 1 : -1, suffix };
  const im = parseComplexPart(imag, decimal);
  return im === undefined ? undefined : { re, im, suffix };
}

function asComplex(value: Scalar, ctx: FunctionContext): Cx | FormulaError {
  if (isError(value)) return value;
  if (typeof value === 'string') {
    const parsed = parseComplex(value.trim(), decimalChar(ctx));
    return parsed ?? error('#NUM!');
  }
  const n = scalarNumber(value, ctx);
  if (isError(n)) return n;
  return { re: n, im: 0, suffix: '' };
}

function decimalChar(ctx: FunctionContext): string {
  return ctx.text(1.1).includes(',') ? ',' : '.';
}

function formatComplex(value: Cx, ctx: FunctionContext): string {
  const decimal = decimalChar(ctx);
  const re = generalNumber(value.re).replace('.', decimal);
  const im = generalNumber(value.im).replace('.', decimal);
  const suffix = value.suffix || 'i';
  if (im === '0' || im === '-0') return re === '-0' ? '0' : re;
  const negative = im.startsWith('-');
  const magnitude = negative ? im.slice(1) : im;
  const imag = magnitude === '1' ? suffix : magnitude + suffix;
  if (re === '0' || re === '-0') return (negative ? '-' : '') + imag;
  return re + (negative ? '-' : '+') + imag;
}

function adoptSuffix(values: readonly Cx[]): '' | 'i' | 'j' | FormulaError {
  let suffix: '' | 'i' | 'j' = '';
  for (const value of values) {
    if (!value.suffix) continue;
    if (!suffix) suffix = value.suffix;
    else if (suffix !== value.suffix) return error('#VALUE!');
  }
  return suffix;
}

function* complexScalars(value: FormulaValue, ctx: FunctionContext): Iterable<Scalar | FormulaError> {
  if (isError(value)) { yield value; return; }
  if (isOmitted(value)) return;
  if (isRange(value)) {
    if (value.length !== 1) { yield error('#VALUE!'); return; }
    for (const cell of ctx.values(value[0]!)) {
      if (cell === null || cell === '') continue;
      yield cell;
    }
    return;
  }
  if (isArray(value)) {
    for (const cell of arrayValues(value)) {
      if (cell === null || cell === '') continue;
      yield cell;
    }
    return;
  }
  const scalar = ctx.scalar(value);
  if (scalar === null || scalar === '') return;
  yield scalar;
}

function collectComplex(args: readonly FormulaExpression[], ctx: FunctionContext): Cx[] | FormulaError {
  const values: Cx[] = [];
  for (const arg of args) {
    for (const cell of complexScalars(ctx.evaluate(arg, true), ctx)) {
      if (isError(cell)) return cell;
      const parsed = asComplex(cell, ctx);
      if (isError(parsed)) return parsed;
      values.push(parsed);
    }
  }
  return values;
}

function binaryComplex(args: readonly FormulaExpression[], ctx: FunctionContext): [Cx, Cx] | FormulaError {
  const bad = arity(args.length, 2, 2);
  if (bad) return bad;
  const left = readScalar(args[0]!, ctx);
  const right = readScalar(args[1]!, ctx);
  if (left === omitted || right === omitted) return error('#VALUE!');
  if (isError(left)) return left;
  if (isError(right)) return right;
  const a = asComplex(left, ctx);
  const b = asComplex(right, ctx);
  if (isError(a)) return a;
  if (isError(b)) return b;
  return [a, b];
}

function unaryComplex(args: readonly FormulaExpression[], ctx: FunctionContext): Cx | FormulaError {
  const bad = arity(args.length, 1, 1);
  if (bad) return bad;
  const value = readScalar(args[0]!, ctx);
  if (value === omitted) return error('#VALUE!');
  if (isError(value)) return value;
  return asComplex(value, ctx);
}

function combine(values: readonly Cx[], re: number, im: number, ctx: FunctionContext): Scalar {
  const suffix = adoptSuffix(values);
  if (isError(suffix)) return suffix;
  if (!Number.isFinite(re) || !Number.isFinite(im)) return error('#NUM!');
  return formatComplex({ re, im, suffix }, ctx);
}

function cxAbs(value: Cx): number {
  return Math.hypot(value.re, value.im);
}

function cxPow(value: Cx, power: number): Cx | FormulaError {
  if (value.re === 0 && value.im === 0) {
    if (power > 0) return { re: 0, im: 0, suffix: value.suffix };
    if (power === 0) return { re: 1, im: 0, suffix: value.suffix };
    return error('#NUM!');
  }
  const radius = cxAbs(value);
  const angle = Math.atan2(value.im, value.re);
  const magnitude = Math.exp(power * Math.log(radius));
  if (!Number.isFinite(magnitude)) return error('#NUM!');
  return { re: magnitude * Math.cos(power * angle), im: magnitude * Math.sin(power * angle), suffix: value.suffix };
}

function cxDiv(left: Cx, right: Cx): Cx | FormulaError {
  const suffix = adoptSuffix([left, right]);
  if (isError(suffix)) return suffix;
  const c = right.re;
  const d = right.im;
  if (c === 0 && d === 0) return error('#NUM!');
  if (Math.abs(c) >= Math.abs(d)) {
    const r = d / c;
    const denom = c + d * r;
    return {
      re: (left.re + left.im * r) / denom,
      im: (left.im - left.re * r) / denom,
      suffix,
    };
  }
  const r = c / d;
  const denom = d + c * r;
  return {
    re: (left.re * r + left.im) / denom,
    im: (left.im * r - left.re) / denom,
    suffix,
  };
}

function cxLn(value: Cx): Cx | FormulaError {
  const radius = cxAbs(value);
  if (radius === 0) return error('#NUM!');
  return { re: Math.log(radius), im: Math.atan2(value.im, value.re), suffix: value.suffix };
}

function cxExp(value: Cx): Cx | FormulaError {
  const magnitude = Math.exp(value.re);
  if (!Number.isFinite(magnitude)) return error('#NUM!');
  return { re: magnitude * Math.cos(value.im), im: magnitude * Math.sin(value.im), suffix: value.suffix };
}

function cxSin(value: Cx): Cx {
  return {
    re: Math.sin(value.re) * Math.cosh(value.im),
    im: Math.cos(value.re) * Math.sinh(value.im),
    suffix: value.suffix,
  };
}

function cxCos(value: Cx): Cx {
  return {
    re: Math.cos(value.re) * Math.cosh(value.im),
    im: -Math.sin(value.re) * Math.sinh(value.im),
    suffix: value.suffix,
  };
}

function cxSinh(value: Cx): Cx {
  return {
    re: Math.sinh(value.re) * Math.cos(value.im),
    im: Math.cosh(value.re) * Math.sin(value.im),
    suffix: value.suffix,
  };
}

function cxCosh(value: Cx): Cx {
  return {
    re: Math.cosh(value.re) * Math.cos(value.im),
    im: Math.sinh(value.re) * Math.sin(value.im),
    suffix: value.suffix,
  };
}

function emitComplex(value: Cx | FormulaError, ctx: FunctionContext): Scalar {
  if (isError(value)) return value;
  if (!Number.isFinite(value.re) || !Number.isFinite(value.im)) return error('#NUM!');
  return formatComplex(value, ctx);
}

const euler = 0.5772156649015329;

function digamma(n: number): number {
  let sum = -euler;
  for (let k = 1; k < n; k++) sum += 1 / k;
  return sum;
}

function hankelAsymptotic(x: number, order: number): { j: number; y: number } {
  const mu = 4 * order * order;
  const eightX = 8 * x;
  let p = 1;
  let q = 0;
  let factor = 1;
  let sign = 1;
  let prev = Infinity;
  for (let k = 1; k <= 30; k++) {
    const odd = 2 * k - 1;
    factor *= (mu - odd * odd) / (k * eightX);
    if (k % 2 === 1) {
      const term = sign * factor;
      if (Math.abs(term) > prev) break;
      prev = Math.abs(term);
      q += term;
      sign = -sign;
    } else {
      const term = sign * factor;
      if (Math.abs(term) > prev) break;
      prev = Math.abs(term);
      p += term;
    }
    if (Math.abs(factor) <= 1e-16) break;
  }
  const phase = x - (order / 2 + 0.25) * Math.PI;
  const scale = Math.sqrt(2 / (Math.PI * x));
  const cos = Math.cos(phase);
  const sin = Math.sin(phase);
  return {
    j: scale * (p * cos - q * sin),
    y: scale * (p * sin + q * cos),
  };
}

function besselJSeries(ax: number, order: number): number {
  let term = 1;
  for (let i = 1; i <= order; i++) term *= ax / (2 * i);
  let sum = term;
  for (let k = 0; k < 300; k++) {
    term *= -(ax * ax) / (4 * (k + 1) * (order + k + 1));
    sum += term;
    if (Math.abs(term) <= Math.abs(sum) * 1e-16) break;
  }
  return sum;
}

function besselJ(x: number, order: number): number {
  if (x === 0) return order === 0 ? 1 : 0;
  const ax = Math.abs(x);
  let val: number;
  if (ax > Math.max(25, order * 1.5 + 10)) {
    val = hankelAsymptotic(ax, order).j;
  } else if (ax > 20 && order > 0) {
    // Miller backward recurrence normalized against Neumann's identity J0(x) + 2*sum(J_{2k}(x)) = 1.
    const top = Math.max(order, Math.ceil(ax)) + 48;
    const upper = top % 2 === 0 ? top : top + 1;
    let next = 0;
    let curr = 1e-30;
    let target = 0;
    let norm = 0;
    for (let m = upper; m >= 1; m--) {
      if (m === order) target = curr;
      if (m % 2 === 0) norm += curr;
      const prev = (2 * m / ax) * curr - next;
      next = curr;
      curr = prev;
      if (Math.abs(curr) > 1e100) {
        curr *= 1e-100;
        next *= 1e-100;
        target *= 1e-100;
        norm *= 1e-100;
      }
    }
    if (order === 0) target = curr;
    const total = curr + 2 * norm;
    val = total === 0 ? Number.NaN : target / total;
  } else {
    val = besselJSeries(ax, order);
  }
  return x < 0 && order % 2 === 1 ? -val : val;
}

function besselI(x: number, order: number): number {
  const ax = Math.abs(x);
  let term = 1;
  for (let i = 1; i <= order; i++) term *= ax / (2 * i);
  let sum = term;
  for (let k = 0; k < 300; k++) {
    term *= (ax * ax) / (4 * (k + 1) * (order + k + 1));
    sum += term;
    if (term <= Math.abs(sum) * 1e-16) break;
    if (!Number.isFinite(sum)) return Number.NaN;
  }
  return x < 0 && order % 2 === 1 ? -sum : sum;
}

function finiteSum(x: number, order: number, signed: boolean): number {
  if (order === 0) return 0;
  let fact = 1;
  for (let i = 1; i < order; i++) fact *= i;
  let term = fact;
  let sum = term;
  for (let k = 1; k < order; k++) {
    term *= (x * x) / (4 * k * (order - k));
    sum += (signed && k % 2 === 1 ? -term : term);
  }
  return sum;
}

function seriesTail(x: number, order: number, modified: boolean): number {
  let term = 1;
  for (let i = 1; i <= order; i++) term *= x / (2 * i);
  let sum = term * (digamma(1) + digamma(order + 1));
  for (let k = 1; k < 200; k++) {
    term *= modified ? (x * x) / (4 * k * (order + k)) : -(x * x) / (4 * k * (order + k));
    const next = term * (digamma(k + 1) + digamma(order + k + 1));
    sum += next;
    if (Math.abs(next) <= Math.abs(sum) * 1e-16) break;
    if (!Number.isFinite(sum)) return Number.NaN;
  }
  return sum;
}

function besselYSeries(x: number, order: number): number {
  const first = finiteSum(x, order, false);
  const j = besselJ(x, order);
  const tail = seriesTail(x, order, false);
  const lead = order === 0 ? first : first * (2 / x) ** order;
  return -(lead / Math.PI) + (2 / Math.PI) * Math.log(x / 2) * j - tail / Math.PI;
}

function besselY(x: number, order: number): number {
  if (x > Math.max(25, order * 1.5 + 10)) return hankelAsymptotic(x, order).y;
  if (order <= 1 && x <= 25) return besselYSeries(x, order);
  let y0 = x > 25 ? hankelAsymptotic(x, 0).y : besselYSeries(x, 0);
  let y1 = x > 25 ? hankelAsymptotic(x, 1).y : besselYSeries(x, 1);
  if (order === 0) return y0;
  if (order === 1) return y1;
  for (let m = 1; m < order; m++) {
    const next = (2 * m / x) * y1 - y0;
    y0 = y1;
    y1 = next;
    if (!Number.isFinite(y1)) return y1;
  }
  return y1;
}

function besselKAsymptotic(x: number, order: number): number {
  const mu = 4 * order * order;
  const eightX = 8 * x;
  let sum = 1;
  let term = 1;
  let prev = Infinity;
  for (let k = 1; k <= 30; k++) {
    const odd = 2 * k - 1;
    term *= (mu - odd * odd) / (k * eightX);
    if (Math.abs(term) > prev) break;
    prev = Math.abs(term);
    sum += term;
    if (Math.abs(term) <= 1e-16) break;
  }
  return Math.sqrt(Math.PI / (2 * x)) * Math.exp(-x) * sum;
}

function besselKSmallOrder(x: number, order: 0 | 1): number {
  if (x > 12) return besselKAsymptotic(x, order);
  const first = finiteSum(x, order, true);
  const i = besselI(x, order);
  const tail = seriesTail(x, order, true);
  const lead = order === 0 ? 0 : 0.5 * first * (2 / x);
  const logTerm = (order === 0 ? -1 : 1) * Math.log(x / 2) * i;
  const tailSign = order === 0 ? 0.5 : -0.5;
  return lead + logTerm + tailSign * tail;
}

function besselK(x: number, order: number): number {
  let k0 = besselKSmallOrder(x, 0);
  if (order === 0) return k0;
  let k1 = besselKSmallOrder(x, 1);
  if (order === 1) return k1;
  for (let m = 1; m < order; m++) {
    const next = k0 + (2 * m / x) * k1;
    k0 = k1;
    k1 = next;
    if (!Number.isFinite(k1)) return k1;
  }
  return k1;
}

function orderOf(n: number): number | FormulaError {
  const order = Math.trunc(n);
  if (order < 0) return error('#NUM!');
  if (order > 200) return error('#NUM!');
  return order;
}

function bessel(kind: 'J' | 'I' | 'Y' | 'K', x: number, n: number): Scalar {
  const order = orderOf(n);
  if (isError(order)) return order;
  if ((kind === 'Y' || kind === 'K') && !(x > 0)) return error('#NUM!');
  const value = kind === 'J' ? besselJ(x, order) : kind === 'I' ? besselI(x, order) : kind === 'Y' ? besselY(x, order) : besselK(x, order);
  return Number.isFinite(value) ? finite(value) : error('#NUM!');
}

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

function erf(x: number): number {
  if (x === 0) return 0;
  const ax = Math.abs(x);
  const value = ax < 1.5 ? erfSeries(ax) : 1 - erfcContinued(ax);
  return (x < 0 ? -1 : 1) * value;
}

function erfc(x: number): number {
  if (x === 0) return 1;
  if (x > 0) return x < 1.5 ? 1 - erfSeries(x) : erfcContinued(x);
  return 2 - erfc(-x);
}

type Measure = { group: string; factor: number; metric: boolean };

const prefixes: readonly { text: string; factor: number; binary: boolean }[] = [
  { text: 'Yi', factor: 2 ** 80, binary: true },
  { text: 'Zi', factor: 2 ** 70, binary: true },
  { text: 'Ei', factor: 2 ** 60, binary: true },
  { text: 'Pi', factor: 2 ** 50, binary: true },
  { text: 'Ti', factor: 2 ** 40, binary: true },
  { text: 'Gi', factor: 2 ** 30, binary: true },
  { text: 'Mi', factor: 2 ** 20, binary: true },
  { text: 'ki', factor: 2 ** 10, binary: true },
  { text: 'da', factor: 1e1, binary: false },
  { text: 'Y', factor: 1e24, binary: false },
  { text: 'Z', factor: 1e21, binary: false },
  { text: 'E', factor: 1e18, binary: false },
  { text: 'P', factor: 1e15, binary: false },
  { text: 'T', factor: 1e12, binary: false },
  { text: 'G', factor: 1e9, binary: false },
  { text: 'M', factor: 1e6, binary: false },
  { text: 'k', factor: 1e3, binary: false },
  { text: 'h', factor: 1e2, binary: false },
  { text: 'e', factor: 1e1, binary: false },
  { text: 'd', factor: 1e-1, binary: false },
  { text: 'c', factor: 1e-2, binary: false },
  { text: 'm', factor: 1e-3, binary: false },
  { text: 'u', factor: 1e-6, binary: false },
  { text: 'n', factor: 1e-9, binary: false },
  { text: 'p', factor: 1e-12, binary: false },
  { text: 'f', factor: 1e-15, binary: false },
  { text: 'a', factor: 1e-18, binary: false },
  { text: 'z', factor: 1e-21, binary: false },
  { text: 'y', factor: 1e-24, binary: false },
];

const inch = 0.0254;
const foot = 0.3048;
const yard = 0.9144;
const mile = 1609.344;
const nautical = 1852;
const surveyMile = 5280 * 1200 / 3937;
const angstrom = 1e-10;
const lightYear = 9.4607304725808e15;
const parsec = 3.0856775814913673e16;
const picaPt = inch / 72;
const pica = inch / 6;
const gallon = 231 * inch ** 3;
const ukGallon = 0.00454609;
const liter = 0.001;
const pound = 0.45359237;
const ounce = 0.028349523125;
const gram = 0.001;
const atmosphere = 101325;
const horsepower = 745.6998715822702;

function len(factor: number, metric = false): Measure {
  return { group: 'length', factor, metric };
}

const measures: Record<string, Measure> = {
  g: { group: 'mass', factor: gram, metric: true },
  sg: { group: 'mass', factor: 14.59390294, metric: false },
  lbm: { group: 'mass', factor: pound, metric: false },
  u: { group: 'mass', factor: 1.6605390666e-27, metric: true },
  ozm: { group: 'mass', factor: ounce, metric: false },
  grain: { group: 'mass', factor: 6.479891e-5, metric: false },
  cwt: { group: 'mass', factor: pound * 100, metric: false },
  shweight: { group: 'mass', factor: pound * 100, metric: false },
  uk_cwt: { group: 'mass', factor: pound * 112, metric: false },
  lcwt: { group: 'mass', factor: pound * 112, metric: false },
  hweight: { group: 'mass', factor: pound * 112, metric: false },
  stone: { group: 'mass', factor: pound * 14, metric: false },
  ton: { group: 'mass', factor: pound * 2000, metric: false },
  uk_ton: { group: 'mass', factor: pound * 2240, metric: false },
  LTON: { group: 'mass', factor: pound * 2240, metric: false },
  brton: { group: 'mass', factor: pound * 2240, metric: false },
  m: len(1, true),
  mi: len(mile),
  Nmi: len(nautical),
  in: len(inch),
  ft: len(foot),
  yd: len(yard),
  ang: len(angstrom, true),
  ell: len(45 * inch),
  ly: len(lightYear),
  parsec: len(parsec),
  pc: len(parsec),
  Picapt: len(picaPt),
  Pica: len(picaPt),
  pica: len(pica),
  survey_mi: len(surveyMile),
  yr: { group: 'time', factor: 365.25 * 86400, metric: false },
  day: { group: 'time', factor: 86400, metric: false },
  d: { group: 'time', factor: 86400, metric: false },
  hr: { group: 'time', factor: 3600, metric: false },
  mn: { group: 'time', factor: 60, metric: false },
  min: { group: 'time', factor: 60, metric: false },
  sec: { group: 'time', factor: 1, metric: true },
  s: { group: 'time', factor: 1, metric: true },
  Pa: { group: 'pressure', factor: 1, metric: true },
  p: { group: 'pressure', factor: 1, metric: true },
  atm: { group: 'pressure', factor: atmosphere, metric: false },
  at: { group: 'pressure', factor: atmosphere, metric: false },
  mmHg: { group: 'pressure', factor: atmosphere / 760, metric: false },
  psi: { group: 'pressure', factor: 6894.757293168361, metric: false },
  Torr: { group: 'pressure', factor: atmosphere / 760, metric: false },
  N: { group: 'force', factor: 1, metric: true },
  dyn: { group: 'force', factor: 1e-5, metric: true },
  dy: { group: 'force', factor: 1e-5, metric: true },
  lbf: { group: 'force', factor: 4.4482216152605, metric: false },
  pond: { group: 'force', factor: 0.00980665, metric: true },
  J: { group: 'energy', factor: 1, metric: true },
  e: { group: 'energy', factor: 1e-7, metric: true },
  c: { group: 'energy', factor: 4.184, metric: true },
  cal: { group: 'energy', factor: 4.1868, metric: true },
  eV: { group: 'energy', factor: 1.6021766208e-19, metric: true },
  ev: { group: 'energy', factor: 1.6021766208e-19, metric: true },
  HPh: { group: 'energy', factor: horsepower * 3600, metric: false },
  hh: { group: 'energy', factor: horsepower * 3600, metric: false },
  Wh: { group: 'energy', factor: 3600, metric: true },
  wh: { group: 'energy', factor: 3600, metric: true },
  flb: { group: 'energy', factor: 1.3558179483314004, metric: false },
  BTU: { group: 'energy', factor: 1055.05585262, metric: false },
  btu: { group: 'energy', factor: 1055.05585262, metric: false },
  HP: { group: 'power', factor: horsepower, metric: false },
  h: { group: 'power', factor: horsepower, metric: false },
  PS: { group: 'power', factor: 735.49875, metric: false },
  W: { group: 'power', factor: 1, metric: true },
  w: { group: 'power', factor: 1, metric: true },
  T: { group: 'magnetism', factor: 1, metric: true },
  ga: { group: 'magnetism', factor: 1e-4, metric: true },
  tsp: { group: 'volume', factor: gallon / 768, metric: false },
  tspm: { group: 'volume', factor: 5e-6, metric: false },
  tbs: { group: 'volume', factor: gallon / 256, metric: false },
  oz: { group: 'volume', factor: gallon / 128, metric: false },
  cup: { group: 'volume', factor: gallon / 16, metric: false },
  pt: { group: 'volume', factor: gallon / 8, metric: false },
  us_pt: { group: 'volume', factor: gallon / 8, metric: false },
  uk_pt: { group: 'volume', factor: ukGallon / 8, metric: false },
  qt: { group: 'volume', factor: gallon / 4, metric: false },
  uk_qt: { group: 'volume', factor: ukGallon / 4, metric: false },
  gal: { group: 'volume', factor: gallon, metric: false },
  uk_gal: { group: 'volume', factor: ukGallon, metric: false },
  l: { group: 'volume', factor: liter, metric: true },
  L: { group: 'volume', factor: liter, metric: true },
  lt: { group: 'volume', factor: liter, metric: true },
  barrel: { group: 'volume', factor: gallon * 42, metric: false },
  bushel: { group: 'volume', factor: 2150.42 * inch ** 3, metric: false },
  GRT: { group: 'volume', factor: 100 * foot ** 3, metric: false },
  regton: { group: 'volume', factor: 100 * foot ** 3, metric: false },
  MTON: { group: 'volume', factor: 40 * foot ** 3, metric: false },
  uk_acre: { group: 'area', factor: 4046.8564224, metric: false },
  us_acre: { group: 'area', factor: 62726400000 / 15499969, metric: false },
  ar: { group: 'area', factor: 100, metric: true },
  ha: { group: 'area', factor: 10000, metric: true },
  Morgen: { group: 'area', factor: 2500, metric: false },
  bit: { group: 'info', factor: 1, metric: true },
  byte: { group: 'info', factor: 8, metric: true },
  'm/h': { group: 'speed', factor: 1 / 3600, metric: true },
  'm/hr': { group: 'speed', factor: 1 / 3600, metric: true },
  'm/s': { group: 'speed', factor: 1, metric: true },
  'm/sec': { group: 'speed', factor: 1, metric: true },
  mph: { group: 'speed', factor: mile / 3600, metric: false },
  kn: { group: 'speed', factor: nautical / 3600, metric: false },
  admkn: { group: 'speed', factor: 1853.184 / 3600, metric: false },
};

const temperatures: Record<string, { toK: (n: number) => number; fromK: (n: number) => number }> = {
  C: { toK: n => n + 273.15, fromK: n => n - 273.15 },
  cel: { toK: n => n + 273.15, fromK: n => n - 273.15 },
  F: { toK: n => (n - 32) * 5 / 9 + 273.15, fromK: n => (n - 273.15) * 9 / 5 + 32 },
  fah: { toK: n => (n - 32) * 5 / 9 + 273.15, fromK: n => (n - 273.15) * 9 / 5 + 32 },
  K: { toK: n => n, fromK: n => n },
  kel: { toK: n => n, fromK: n => n },
  Rank: { toK: n => n * 5 / 9, fromK: n => n * 9 / 5 },
  Reau: { toK: n => n * 1.25 + 273.15, fromK: n => (n - 273.15) * 0.8 },
};

function poweredStem(token: string): { stem: string; power: number } | undefined {
  const match = /^(.*?)(?:\^(2|3)|(2|3))$/u.exec(token);
  if (!match || !match[1]) return undefined;
  return { stem: match[1], power: Number(match[2] ?? match[3]) };
}

function resolveUnit(token: string): { group: string; factor: number } | { temperature: keyof typeof temperatures } | undefined {
  const temperature = temperatures[token];
  if (temperature) return { temperature: token };
  const direct = lookupStem(token, 1, 1, false);
  if (direct) return direct;
  for (const prefix of prefixes) {
    if (!token.startsWith(prefix.text) || token.length === prefix.text.length) continue;
    const resolved = lookupStem(token.slice(prefix.text.length), prefix.factor, 1, prefix.binary);
    if (resolved) return resolved;
  }
  return undefined;
}

function lookupStem(token: string, prefix: number, power: number, binary: boolean): { group: string; factor: number } | undefined {
  const powered = power === 1 ? poweredStem(token) : undefined;
  const stem = powered?.stem ?? token;
  const exponent = powered?.power ?? power;
  const unit = measures[stem];
  if (!unit) return undefined;
  if (exponent !== 1 && unit.group !== 'length') return undefined;
  if (prefix !== 1 || binary) {
    if (binary) {
      if (unit.group !== 'info') return undefined;
    } else if (!unit.metric) return undefined;
  }
  const linear = unit.factor * prefix;
  const factor = exponent === 1 ? linear : linear ** exponent;
  const group = exponent === 2 ? 'area' : exponent === 3 ? 'volume' : unit.group;
  return { group, factor };
}

function convertUnits(number: number, from: string, to: string): Scalar {
  const left = resolveUnit(from);
  const right = resolveUnit(to);
  if (!left || !right) return error('#N/A');
  if ('temperature' in left || 'temperature' in right) {
    if (!('temperature' in left) || !('temperature' in right)) return error('#N/A');
    const kelvin = temperatures[left.temperature]!.toK(number);
    return finite(temperatures[right.temperature]!.fromK(kelvin));
  }
  if (left.group !== right.group || right.factor === 0) return error('#N/A');
  return finite(number * left.factor / right.factor);
}

function spec(name: string, minArgs: number, maxArgs: number, signature: FunctionSignature, evaluate: FunctionSpec['evaluate']): FunctionSpec {
  return { name, category: 'engineering', minArgs, maxArgs, signature, evaluate };
}

function besselSpec(name: 'BESSELI' | 'BESSELJ' | 'BESSELK' | 'BESSELY', kind: 'I' | 'J' | 'K' | 'Y'): FunctionSpec {
  return spec(name, 2, 2, [['x', 'n']], (args, ctx) => {
    const x = readNumber(args[0], ctx);
    const n = readNumber(args[1], ctx);
    if (x === omitted || n === omitted) return error('#NUM!');
    if (isError(x)) return x;
    if (isError(n)) return n;
    return bessel(kind, x, n);
  });
}

export const engineeringFunctions: readonly FunctionSpec[] = [
  spec('BIN2DEC', 1, 1, [['number']], (args, ctx) => baseIn('BIN2DEC', 'bin', 'dec', args, ctx)),
  spec('BIN2HEX', 1, 2, placed, (args, ctx) => baseIn('BIN2HEX', 'bin', 'hex', args, ctx)),
  spec('BIN2OCT', 1, 2, placed, (args, ctx) => baseIn('BIN2OCT', 'bin', 'oct', args, ctx)),
  spec('DEC2BIN', 1, 2, placed, (args, ctx) => baseOut('bin', args, ctx)),
  spec('DEC2HEX', 1, 2, placed, (args, ctx) => baseOut('hex', args, ctx)),
  spec('DEC2OCT', 1, 2, placed, (args, ctx) => baseOut('oct', args, ctx)),
  spec('HEX2BIN', 1, 2, placed, (args, ctx) => baseIn('HEX2BIN', 'hex', 'bin', args, ctx)),
  spec('HEX2DEC', 1, 1, [['number']], (args, ctx) => baseIn('HEX2DEC', 'hex', 'dec', args, ctx)),
  spec('HEX2OCT', 1, 2, placed, (args, ctx) => baseIn('HEX2OCT', 'hex', 'oct', args, ctx)),
  spec('OCT2BIN', 1, 2, placed, (args, ctx) => baseIn('OCT2BIN', 'oct', 'bin', args, ctx)),
  spec('OCT2DEC', 1, 1, [['number']], (args, ctx) => baseIn('OCT2DEC', 'oct', 'dec', args, ctx)),
  spec('OCT2HEX', 1, 2, placed, (args, ctx) => baseIn('OCT2HEX', 'oct', 'hex', args, ctx)),
  spec('BITAND', 2, 2, pair, (args, ctx) => {
    const left = bitNumber(args[0]!, ctx);
    const right = bitNumber(args[1]!, ctx);
    if (isError(left)) return left;
    if (isError(right)) return right;
    return finishBits(left & right);
  }),
  spec('BITOR', 2, 2, pair, (args, ctx) => {
    const left = bitNumber(args[0]!, ctx);
    const right = bitNumber(args[1]!, ctx);
    if (isError(left)) return left;
    if (isError(right)) return right;
    return finishBits(left | right);
  }),
  spec('BITXOR', 2, 2, pair, (args, ctx) => {
    const left = bitNumber(args[0]!, ctx);
    const right = bitNumber(args[1]!, ctx);
    if (isError(left)) return left;
    if (isError(right)) return right;
    return finishBits(left ^ right);
  }),
  spec('BITLSHIFT', 2, 2, [['number', 'shift_amount']], (args, ctx) => {
    const number = bitNumber(args[0]!, ctx);
    const shift = shiftAmount(args[1]!, ctx);
    if (isError(number)) return number;
    if (isError(shift)) return shift;
    if (shift >= 0) return finishBits(number << BigInt(shift));
    return finishBits(number >> BigInt(-shift));
  }),
  spec('BITRSHIFT', 2, 2, [['number', 'shift_amount']], (args, ctx) => {
    const number = bitNumber(args[0]!, ctx);
    const shift = shiftAmount(args[1]!, ctx);
    if (isError(number)) return number;
    if (isError(shift)) return shift;
    if (shift >= 0) return finishBits(number >> BigInt(shift));
    return finishBits(number << BigInt(-shift));
  }),
  spec('COMPLEX', 2, 3, [['real_num', 'i_num', '[suffix]']], (args, ctx) => {
    const real = readNumber(args[0], ctx);
    const imag = readNumber(args[1], ctx);
    if (real === omitted || imag === omitted) return error('#NUM!');
    if (isError(real)) return real;
    if (isError(imag)) return imag;
    let suffix: 'i' | 'j' = 'i';
    if (args.length === 3) {
      const raw = readScalar(args[2]!, ctx);
      if (isError(raw)) return raw;
      if (raw === omitted || raw === null) suffix = 'i';
      else if (typeof raw === 'string' && (raw === 'i' || raw === 'j')) suffix = raw;
      else return error('#VALUE!');
    }
    return formatComplex({ re: real, im: imag, suffix }, ctx);
  }),
  spec('IMABS', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    return isError(value) ? value : finite(cxAbs(value));
  }),
  spec('IMAGINARY', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    return isError(value) ? value : finite(value.im);
  }),
  spec('IMREAL', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    return isError(value) ? value : finite(value.re);
  }),
  spec('IMARGUMENT', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    if (isError(value)) return value;
    if (value.re === 0 && value.im === 0) return error('#DIV/0!');
    return finite(Math.atan2(value.im, value.re));
  }),
  spec('IMCONJUGATE', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    return isError(value) ? value : formatComplex({ ...value, im: -value.im }, ctx);
  }),
  spec('IMSUM', 1, 255, [['inumber1', '[inumber2]'], true], (args, ctx) => {
    const values = collectComplex(args, ctx);
    if (isError(values)) return values;
    let re = 0, im = 0;
    for (const value of values) { re += value.re; im += value.im; }
    return combine(values, re, im, ctx);
  }),
  spec('IMSUB', 2, 2, pair, (args, ctx) => {
    const pair = binaryComplex(args, ctx);
    if (isError(pair)) return pair;
    return combine(pair, pair[0].re - pair[1].re, pair[0].im - pair[1].im, ctx);
  }),
  spec('IMPRODUCT', 1, 255, [['inumber1', '[inumber2]'], true], (args, ctx) => {
    const values = collectComplex(args, ctx);
    if (isError(values)) return values;
    let re = 1, im = 0;
    for (const value of values) {
      const nextRe = re * value.re - im * value.im;
      im = re * value.im + im * value.re;
      re = nextRe;
    }
    return combine(values, re, im, ctx);
  }),
  spec('IMDIV', 2, 2, pair, (args, ctx) => {
    const pair = binaryComplex(args, ctx);
    if (isError(pair)) return pair;
    return emitComplex(cxDiv(pair[0], pair[1]), ctx);
  }),
  spec('IMPOWER', 2, 2, [['inumber', 'number']], (args, ctx) => {
    const value = readScalar(args[0]!, ctx);
    const power = readNumber(args[1], ctx);
    if (value === omitted || power === omitted) return error('#NUM!');
    if (isError(value)) return value;
    if (isError(power)) return power;
    const parsed = asComplex(value, ctx);
    if (isError(parsed)) return parsed;
    return emitComplex(cxPow(parsed, power), ctx);
  }),
  spec('IMSQRT', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    return isError(value) ? value : emitComplex(cxPow(value, 0.5), ctx);
  }),
  spec('IMEXP', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    return isError(value) ? value : emitComplex(cxExp(value), ctx);
  }),
  spec('IMLN', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    return isError(value) ? value : emitComplex(cxLn(value), ctx);
  }),
  spec('IMLOG10', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    if (isError(value)) return value;
    const logged = cxLn(value);
    if (isError(logged)) return logged;
    const scale = Math.log(10);
    return emitComplex({ re: logged.re / scale, im: logged.im / scale, suffix: value.suffix }, ctx);
  }),
  spec('IMLOG2', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    if (isError(value)) return value;
    const logged = cxLn(value);
    if (isError(logged)) return logged;
    const scale = Math.log(2);
    return emitComplex({ re: logged.re / scale, im: logged.im / scale, suffix: value.suffix }, ctx);
  }),
  spec('IMSIN', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    return isError(value) ? value : emitComplex(cxSin(value), ctx);
  }),
  spec('IMSINH', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    return isError(value) ? value : emitComplex(cxSinh(value), ctx);
  }),
  spec('IMCOS', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    return isError(value) ? value : emitComplex(cxCos(value), ctx);
  }),
  spec('IMCOSH', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    return isError(value) ? value : emitComplex(cxCosh(value), ctx);
  }),
  spec('IMTAN', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    if (isError(value)) return value;
    return emitComplex(cxDiv(cxSin(value), cxCos(value)), ctx);
  }),
  spec('IMCSC', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    if (isError(value)) return value;
    return emitComplex(cxDiv({ re: 1, im: 0, suffix: value.suffix }, cxSin(value)), ctx);
  }),
  spec('IMCSCH', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    if (isError(value)) return value;
    return emitComplex(cxDiv({ re: 1, im: 0, suffix: value.suffix }, cxSinh(value)), ctx);
  }),
  spec('IMSEC', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    if (isError(value)) return value;
    return emitComplex(cxDiv({ re: 1, im: 0, suffix: value.suffix }, cxCos(value)), ctx);
  }),
  spec('IMSECH', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    if (isError(value)) return value;
    return emitComplex(cxDiv({ re: 1, im: 0, suffix: value.suffix }, cxCosh(value)), ctx);
  }),
  spec('IMCOT', 1, 1, [['inumber']], (args, ctx) => {
    const value = unaryComplex(args, ctx);
    if (isError(value)) return value;
    return emitComplex(cxDiv(cxCos(value), cxSin(value)), ctx);
  }),
  besselSpec('BESSELI', 'I'),
  besselSpec('BESSELJ', 'J'),
  besselSpec('BESSELK', 'K'),
  besselSpec('BESSELY', 'Y'),
  spec('ERF', 1, 2, [['lower_limit', '[upper_limit]']], (args, ctx) => {
    const lower = readNumber(args[0], ctx);
    if (lower === omitted) return error('#NUM!');
    if (isError(lower)) return lower;
    if (args.length < 2) return finite(erf(lower));
    const upper = readNumber(args[1], ctx);
    if (upper === omitted) return finite(erf(lower));
    if (isError(upper)) return upper;
    return finite(erf(upper) - erf(lower));
  }),
  spec('ERF.PRECISE', 1, 1, single, (args, ctx) => {
    const n = readNumber(args[0], ctx);
    if (n === omitted) return error('#NUM!');
    return isError(n) ? n : finite(erf(n));
  }),
  spec('ERFC', 1, 1, single, (args, ctx) => {
    const n = readNumber(args[0], ctx);
    if (n === omitted) return error('#NUM!');
    return isError(n) ? n : finite(erfc(n));
  }),
  spec('ERFC.PRECISE', 1, 1, single, (args, ctx) => {
    const n = readNumber(args[0], ctx);
    if (n === omitted) return error('#NUM!');
    return isError(n) ? n : finite(erfc(n));
  }),
  spec('DELTA', 1, 2, [['number1', '[number2]']], (args, ctx) => {
    const left = readNumber(args[0], ctx);
    const right = args.length < 2 ? 0 : readNumber(args[1], ctx);
    if (left === omitted || right === omitted) return error('#VALUE!');
    if (isError(left)) return left;
    if (isError(right)) return right;
    return left === right ? 1 : 0;
  }),
  spec('GESTEP', 1, 2, [['number', '[step]']], (args, ctx) => {
    const number = readNumber(args[0], ctx);
    const step = args.length < 2 ? 0 : readNumber(args[1], ctx);
    if (number === omitted || step === omitted) return error('#VALUE!');
    if (isError(number)) return number;
    if (isError(step)) return step;
    return number >= step ? 1 : 0;
  }),
  spec('CONVERT', 3, 3, [['number', 'from_unit', 'to_unit']], (args, ctx) => {
    const number = readNumber(args[0], ctx);
    const from = readScalar(args[1]!, ctx);
    const to = readScalar(args[2]!, ctx);
    if (number === omitted || from === omitted || to === omitted) return error('#VALUE!');
    if (isError(number)) return number;
    if (isError(from)) return from;
    if (isError(to)) return to;
    if (typeof from !== 'string' || typeof to !== 'string' || from === '' || to === '') return error('#N/A');
    return convertUnits(number, from, to);
  }),
];
