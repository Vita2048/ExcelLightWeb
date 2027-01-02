import type { FormulaExpression } from '../../core/formula-references';
import {
  arrayFromMatrix, error, finite, isArray, isError, isOmitted, isRange,
  type FormulaArray, type FormulaError, type FormulaValue, type Range, type Scalar,
} from '../formula-values';
import {
  aggregate, aggregateInputs, collectNumbers, conditional, evaluateScalarArgs, logicalValue,
  medianOf, modeOf, multiConditional, nthExtreme, percentileOf,
} from './helpers';
import type { FunctionContext, FunctionSignature, FunctionSpec } from './types';

const rounding: FunctionSignature = [['number', 'num_digits']];
const singleNum: FunctionSignature = [['number']];

function round(name: string, number: number, places: number): Scalar {
  places = Math.trunc(places);
  if (name !== 'ROUND' && (places > 308 || (name === 'ROUNDUP' && places < -308))) return error('#VALUE!');
  if (number === 0 || places > 308) return number;
  if (places < -308) return 0;
  function shift(value: number, amount: number) {
    const [digits, exponent] = String(value).split('e');
    return Number(digits + 'e' + (Number(exponent ?? 0) + amount));
  }
  const scaled = shift(Math.abs(number), places);
  if (!Number.isFinite(scaled)) return number;
  const operation = name === 'ROUNDUP' ? Math.ceil : name === 'ROUNDDOWN' ? Math.floor : Math.round;
  return finite(Math.sign(number) * shift(operation(scaled), -places));
}

function evaluateRound(name: 'ROUND' | 'ROUNDUP' | 'ROUNDDOWN', args: readonly FormulaExpression[], ctx: FunctionContext): Scalar {
  const values = evaluateScalarArgs(args, ctx);
  if (!Array.isArray(values)) return values;
  if (values.length !== 2) return error('#VALUE!');
  const number = ctx.number(values[0] ?? null), places = ctx.number(values[1]!);
  return Number.isNaN(number) || Number.isNaN(places) ? error('#VALUE!') :
    Number.isFinite(number) && Number.isFinite(places) ? round(name, number, places) : error('#NUM!');
}

function oneNum(
  name: string,
  fn: (value: number) => Scalar,
  signature: FunctionSignature = singleNum,
): FunctionSpec {
  return {
    name,
    category: 'math',
    minArgs: 1,
    maxArgs: 1,
    signature,
    evaluate(args, ctx): Scalar {
      const values = evaluateScalarArgs(args, ctx);
      if (!Array.isArray(values)) return values;
      if (values.length !== 1) return error('#VALUE!');
      const n = ctx.number(values[0] ?? null);
      return Number.isNaN(n) ? error('#VALUE!') : Number.isFinite(n) ? fn(n) : error('#NUM!');
    },
  };
}

function twoNums(
  name: string,
  signature: FunctionSignature,
  fn: (a: number, b: number) => Scalar,
): FunctionSpec {
  return {
    name,
    category: 'math',
    minArgs: 2,
    maxArgs: 2,
    signature,
    evaluate(args, ctx): Scalar {
      const values = evaluateScalarArgs(args, ctx);
      if (!Array.isArray(values)) return values;
      if (values.length !== 2) return error('#VALUE!');
      const a = ctx.number(values[0] ?? null);
      const b = ctx.number(values[1] ?? null);
      return Number.isNaN(a) || Number.isNaN(b) ? error('#VALUE!') :
        Number.isFinite(a) && Number.isFinite(b) ? fn(a, b) : error('#NUM!');
    },
  };
}

function numArgOrDefault(expr: FormulaExpression | undefined, fallback: number, ctx: FunctionContext): number | FormulaError {
  if (!expr) return fallback;
  const raw = ctx.evaluate(expr);
  if (isOmitted(raw)) return fallback;
  const s = ctx.scalar(raw);
  if (isError(s)) return s;
  const n = ctx.number(s);
  return Number.isNaN(n) ? error('#VALUE!') : Number.isFinite(n) ? n : error('#NUM!');
}

function gcdPair(a: number, b: number): number {
  let x = Math.abs(Math.trunc(a));
  let y = Math.abs(Math.trunc(b));
  while (y !== 0) {
    const t = x % y;
    x = y;
    y = t;
  }
  return x;
}

function collectWholeInts(args: readonly FormulaExpression[], ctx: FunctionContext): number[] | FormulaError {
  const out: number[] = [];
  for (const val of aggregateInputs(args, ctx, 2)) {
    if (isError(val)) return val;
    if (typeof val !== 'number') continue;
    if (val < 0) return error('#NUM!');
    out.push(Math.trunc(val));
  }
  return out;
}

function subtotal(args: readonly FormulaExpression[], ctx: FunctionContext): Scalar {
  if (args.length < 2 || args.length > 255) return error('#VALUE!');
  const value = ctx.scalar(ctx.evaluate(args[0]!));
  if (isError(value)) return value;
  if (typeof value !== 'number') return error('#VALUE!');
  const code = Math.trunc(value), operation = code > 100 ? code - 100 : code;
  if (operation < 1 || operation > 11) return error('#VALUE!');
  const ranges: Range[] = [];
  for (const arg of args.slice(1)) {
    const target = ctx.evaluate(arg);
    if (!isRange(target) || target.length === 0) return error('#VALUE!');
    for (const r of target) ranges.push(r);
  }
  function* eligible() {
    for (const range of ranges) yield* ctx.values(range, { skipHidden: code > 100 });
  }
  return aggregate(operation, eligible());
}

function evaluateAggregate(args: readonly FormulaExpression[], ctx: FunctionContext): Scalar {
  if (args.length < 3 || args.length > 255) return error('#VALUE!');
  const codeVal = ctx.scalar(ctx.evaluate(args[0]!));
  if (isError(codeVal)) return codeVal;
  const code = Math.trunc(ctx.number(codeVal));
  const optVal = ctx.scalar(ctx.evaluate(args[1]!));
  if (isError(optVal)) return optVal;
  const opt = Math.trunc(ctx.number(optVal));
  if (!Number.isFinite(code) || code < 1 || code > 19 || !Number.isFinite(opt) || opt < 0 || opt > 7) {
    return error('#VALUE!');
  }

  const ignoreNested = opt <= 3;
  const skipHidden = opt === 1 || opt === 3 || opt === 5 || opt === 7;
  const ignoreErrors = opt === 2 || opt === 3 || opt === 6 || opt === 7;

  if (code >= 12) {
    const srcVal = ctx.evaluate(args[2]!, true);
    if (isError(srcVal)) return srcVal;
    const nums: number[] = [];
    const pushItem = (item: Scalar): FormulaError | undefined => {
      if (isError(item)) return ignoreErrors ? undefined : item;
      if (typeof item === 'number') nums.push(item);
      return undefined;
    };
    if (isRange(srcVal)) {
      for (const r of srcVal) {
        const iter = (ignoreNested || skipHidden) ? ctx.values(r, { skipHidden, skipSubtotals: ignoreNested }) : ctx.values(r);
        for (const item of iter) {
          const err = pushItem(item);
          if (err) return err;
        }
      }
    } else if (isArray(srcVal)) {
      for (let r = 0; r < srcVal.rows; r++) for (let c = 0; c < srcVal.columns; c++) {
        const err = pushItem(srcVal.at(r, c));
        if (err) return err;
      }
    } else {
      return error('#VALUE!');
    }

    if (code === 12) return medianOf(nums);
    if (code === 13) return modeOf(nums);
    if (args.length < 4) return error('#VALUE!');
    const kVal = ctx.scalar(ctx.evaluate(args[3]!));
    if (isError(kVal)) return kVal;
    const k = ctx.number(kVal);
    if (!Number.isFinite(k)) return error('#VALUE!');
    if (code === 14 || code === 15) return nthExtreme(nums, k, code === 14);
    if (code === 16 || code === 18) return percentileOf(nums, k, code === 16);
    const q = Math.trunc(k);
    if (code === 17 && (q < 0 || q > 4)) return error('#NUM!');
    if (code === 19 && (q < 1 || q > 3)) return error('#NUM!');
    return percentileOf(nums, q / 4, code === 17);
  }

  const collected: Scalar[] = [];
  for (const arg of args.slice(2)) {
    const val = ctx.evaluate(arg, true);
    if (isError(val)) {
      if (!ignoreErrors) return val;
      continue;
    }
    if (isRange(val)) {
      for (const r of val) {
        const iter = (ignoreNested || skipHidden) ? ctx.values(r, { skipHidden, skipSubtotals: ignoreNested }) : ctx.values(r);
        for (const item of iter) {
          if (ignoreErrors && isError(item)) continue;
          collected.push(item);
        }
      }
    } else if (isArray(val)) {
      for (let r = 0; r < val.rows; r++) for (let c = 0; c < val.columns; c++) {
        const item = val.at(r, c);
        if (ignoreErrors && isError(item)) continue;
        collected.push(item);
      }
    } else {
      const s = ctx.scalar(val);
      if (ignoreErrors && isError(s)) continue;
      collected.push(s);
    }
  }
  return aggregate(code, collected);
}

function numericMatrix(arr: FormulaArray): number[] | FormulaError {
  const out = new Array<number>(arr.rows * arr.columns);
  for (let r = 0; r < arr.rows; r++) for (let c = 0; c < arr.columns; c++) {
    const v = arr.at(r, c);
    if (isError(v)) return v;
    if (typeof v !== 'number') return error('#VALUE!');
    out[r * arr.columns + c] = v;
  }
  return out;
}

function matrixBlankZero(arr: FormulaArray): number[] | FormulaError {
  const out = new Array<number>(arr.rows * arr.columns);
  for (let r = 0; r < arr.rows; r++) for (let c = 0; c < arr.columns; c++) {
    const v = arr.at(r, c);
    if (isError(v)) return v;
    if (v === null) {
      out[r * arr.columns + c] = 0;
      continue;
    }
    if (typeof v !== 'number') return error('#VALUE!');
    out[r * arr.columns + c] = v;
  }
  return out;
}

function combinRounded(n: number, k: number): number | FormulaError {
  if (n < 0 || k < 0 || k > n) return error('#NUM!');
  const r = Math.min(k, n - k);
  let res = 1;
  for (let i = 1; i <= r; i++) {
    res = (res * (n - r + i)) / i;
    if (!Number.isFinite(res)) return error('#NUM!');
  }
  return Math.round(res);
}

function recip(den: number): Scalar {
  if (den === 0) return error('#DIV/0!');
  return finite(1 / den);
}

function preciseMultiple(n: number, significance: number, toward: 'ceil' | 'floor'): Scalar {
  if (n === 0 || significance === 0) return 0;
  const step = Math.abs(significance);
  const raw = n / step;
  const rounded = Math.round(raw);
  const quotient = Math.abs(raw - rounded) <= 1e-12 * Math.max(1, Math.abs(raw)) ? rounded : raw;
  const units = toward === 'ceil' ? Math.ceil(quotient) : Math.floor(quotient);
  return finite(units * step);
}

function parseArabicRoman(input: string): Scalar {
  const trimmed = input.trim().toUpperCase();
  if (!trimmed) return 0;
  const negative = trimmed.startsWith('-');
  const text = negative ? trimmed.slice(1).trim() : trimmed;
  if (!text || !/^[MDCLXVI]+$/u.test(text)) return error('#VALUE!');
  if (/([VLD])\1|(I{4}|X{4}|C{4}|M{4})/u.test(text)) return error('#VALUE!');
  const values: Readonly<Record<string, number>> = { M: 1000, D: 500, C: 100, L: 50, X: 10, V: 5, I: 1 };
  let total = 0;
  let maxGroup = Infinity;
  let i = 0;
  while (i < text.length) {
    const ch = text[i]!;
    const current = values[ch]!;
    const next = i + 1 < text.length ? values[text[i + 1]!]! : 0;
    if (current < next) {
      if (ch === 'D' || ch === 'M') return error('#VALUE!');
      if (i > 0 && values[text[i - 1]!]! <= current && text[i - 1] !== undefined) {
        // Reject two identical/smaller digits before a larger numeral (e.g., IIX, VIX).
        if (values[text[i - 1]!]! < next) return error('#VALUE!');
      }
      const group = next - current;
      if (group > maxGroup) return error('#VALUE!');
      maxGroup = current - 1;
      total += group;
      i += 2;
    } else {
      if (current > maxGroup) return error('#VALUE!');
      total += current;
      i += 1;
    }
  }
  return negative ? -total : total;
}

/** Greedy subtractive tokens. Each form includes every less-concise form. */
function romanTokens(form: number): readonly (readonly [number, string])[] {
  const tokens: [number, string][] = [
    [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'],
    [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
  ];
  if (form >= 1) tokens.push([950, 'LM'], [450, 'LD'], [95, 'VC'], [45, 'VL']);
  if (form >= 2) tokens.push([990, 'XM'], [490, 'XD'], [99, 'IC'], [49, 'IL']);
  if (form >= 3) tokens.push([995, 'VM'], [495, 'VD']);
  if (form >= 4) tokens.push([999, 'IM'], [499, 'ID']);
  tokens.sort((a, b) => b[0] - a[0]);
  return tokens;
}

function solveSquare(src: readonly number[], n: number): { det: number; inverse: number[] } | 'singular' {
  const cols = n * 2;
  const m = new Array<number>(n * cols);
  let maxAbs = 0;
  for (let r = 0; r < n; r++) {
    for (let c = 0; c < n; c++) {
      const value = src[r * n + c] ?? 0;
      maxAbs = Math.max(maxAbs, Math.abs(value));
      m[r * cols + c] = value;
      m[r * cols + n + c] = r === c ? 1 : 0;
    }
  }
  if (maxAbs === 0) return 'singular';
  const eps = 1e-12 * maxAbs;
  let det = 1;
  let sign = 1;
  for (let col = 0; col < n; col++) {
    let pivot = col;
    let best = Math.abs(m[col * cols + col] ?? 0);
    for (let r = col + 1; r < n; r++) {
      const mag = Math.abs(m[r * cols + col] ?? 0);
      if (mag > best) {
        best = mag;
        pivot = r;
      }
    }
    if (best <= eps) return 'singular';
    if (pivot !== col) {
      for (let c = 0; c < cols; c++) {
        const tmp = m[col * cols + c] ?? 0;
        m[col * cols + c] = m[pivot * cols + c] ?? 0;
        m[pivot * cols + c] = tmp;
      }
      sign = -sign;
    }
    const piv = m[col * cols + col] ?? 0;
    det *= piv;
    for (let c = 0; c < cols; c++) m[col * cols + c] = (m[col * cols + c] ?? 0) / piv;
    for (let r = 0; r < n; r++) {
      if (r === col) continue;
      const factor = m[r * cols + col] ?? 0;
      if (factor === 0) continue;
      for (let c = 0; c < cols; c++) {
        m[r * cols + c] = (m[r * cols + c] ?? 0) - factor * (m[col * cols + c] ?? 0);
      }
    }
  }
  const inverse = new Array<number>(n * n);
  for (let r = 0; r < n; r++) for (let c = 0; c < n; c++) inverse[r * n + c] = m[r * cols + n + c] ?? 0;
  return { det: sign * det, inverse };
}

export const mathFunctions: readonly FunctionSpec[] = [
  {
    name: 'SUM',
    category: 'math',
    minArgs: 1,
    maxArgs: 255,
    signature: [['number1', '[number2]'], true],
    evaluate(args, ctx) {
      if (!args.length) return error('#VALUE!');
      return aggregate(9, aggregateInputs(args, ctx, 9));
    },
  },
  {
    name: 'PRODUCT',
    category: 'math',
    minArgs: 1,
    maxArgs: 255,
    signature: [['number1', '[number2]'], true],
    evaluate(args, ctx) {
      if (!args.length) return error('#VALUE!');
      return aggregate(6, aggregateInputs(args, ctx, 6));
    },
  },
  {
    name: 'SUMSQ',
    category: 'math',
    minArgs: 1,
    maxArgs: 255,
    signature: [['number1', '[number2]'], true],
    evaluate(args, ctx) {
      const nums = collectNumbers(args, ctx);
      if (isError(nums)) return nums;
      let total = 0;
      for (const n of nums) total += n * n;
      return finite(total);
    },
  },
  {
    name: 'SUMPRODUCT',
    category: 'math',
    minArgs: 1,
    maxArgs: 255,
    signature: [['array1', '[array2]'], true],
    evaluate(args, ctx): Scalar {
      if (!args.length) return error('#VALUE!');
      const arrays: FormulaArray[] = [];
      let rows = 0;
      let cols = 0;
      for (const arg of args) {
        const val = ctx.evaluate(arg, true);
        if (isError(val)) return val;
        const arr = ctx.arrayOf(val);
        if (!arr) return error('#VALUE!');
        if (!arrays.length) {
          rows = arr.rows;
          cols = arr.columns;
        } else if (arr.rows !== rows || arr.columns !== cols) {
          return error('#VALUE!');
        }
        arrays.push(arr);
      }
      let sum = 0;
      for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) {
        let prod = 1;
        for (const arr of arrays) {
          const v = arr.at(r, c);
          if (isError(v)) return v;
          prod *= typeof v === 'number' ? v : 0;
        }
        sum += prod;
      }
      return finite(sum);
    },
  },
  {
    name: 'ABS',
    category: 'math',
    minArgs: 1,
    maxArgs: 1,
    signature: singleNum,
    evaluate(args, ctx) {
      const values = evaluateScalarArgs(args, ctx);
      if (!Array.isArray(values)) return values;
      if (values.length !== 1) return error('#VALUE!');
      const number = ctx.number(values[0] ?? null);
      return Number.isNaN(number) ? error('#VALUE!') : finite(Math.abs(number));
    },
  },
  {
    name: 'ROUND',
    category: 'math',
    minArgs: 2,
    maxArgs: 2,
    signature: rounding,
    evaluate: (args, ctx) => evaluateRound('ROUND', args, ctx),
  },
  {
    name: 'ROUNDUP',
    category: 'math',
    minArgs: 2,
    maxArgs: 2,
    signature: rounding,
    evaluate: (args, ctx) => evaluateRound('ROUNDUP', args, ctx),
  },
  {
    name: 'ROUNDDOWN',
    category: 'math',
    minArgs: 2,
    maxArgs: 2,
    signature: rounding,
    evaluate: (args, ctx) => evaluateRound('ROUNDDOWN', args, ctx),
  },
  {
    name: 'INT',
    category: 'math',
    minArgs: 1,
    maxArgs: 1,
    signature: singleNum,
    evaluate: (args, ctx) => oneNum('INT', n => finite(Math.floor(n))).evaluate(args, ctx),
  },
  {
    name: 'TRUNC',
    category: 'math',
    minArgs: 1,
    maxArgs: 2,
    signature: [['number', '[num_digits]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 1 || args.length > 2) return error('#VALUE!');
      const n = numArgOrDefault(args[0], 0, ctx);
      if (isError(n)) return n;
      const d = numArgOrDefault(args[1], 0, ctx);
      if (isError(d)) return d;
      return round('ROUNDDOWN', n, d);
    },
  },
  twoNums('MOD', [['number', 'divisor']], (n, d) => d === 0 ? error('#DIV/0!') : finite(n - d * Math.floor(n / d))),
  twoNums('POWER', [['number', 'power']], (base, exp) => {
    if (base === 0 && exp === 0) return error('#NUM!');
    if (base === 0 && exp < 0) return error('#DIV/0!');
    const res = Math.pow(base, exp);
    return Number.isNaN(res) ? error('#NUM!') : finite(res);
  }),
  oneNum('SQRT', n => n < 0 ? error('#NUM!') : finite(Math.sqrt(n))),
  oneNum('SIGN', n => n > 0 ? 1 : n < 0 ? -1 : 0),
  {
    name: 'RAND',
    category: 'math',
    minArgs: 0,
    maxArgs: 0,
    volatile: true,
    signature: [[]],
    evaluate: (args, ctx) => args.length === 0 ? finite(ctx.random()) : error('#VALUE!'),
  },
  {
    name: 'RANDBETWEEN',
    category: 'math',
    minArgs: 2,
    maxArgs: 2,
    volatile: true,
    signature: [['bottom', 'top']],
    evaluate(args, ctx): Scalar {
      const values = evaluateScalarArgs(args, ctx);
      if (!Array.isArray(values)) return values;
      if (values.length !== 2) return error('#VALUE!');
      const a = ctx.number(values[0] ?? null);
      const b = ctx.number(values[1] ?? null);
      if (Number.isNaN(a) || Number.isNaN(b)) return error('#VALUE!');
      if (!Number.isFinite(a) || !Number.isFinite(b) || a > b) return error('#NUM!');
      const lo = Math.ceil(a);
      const hi = Math.floor(b);
      if (lo > hi) return error('#NUM!');
      const u = Math.min(Math.max(ctx.random(), 0), 1 - Number.EPSILON);
      return lo + Math.floor(u * (hi - lo + 1));
    },
  },
  twoNums('CEILING', [['number', 'significance']], (n, s) => {
    if (s === 0) return 0;
    if (n > 0 && s < 0) return error('#NUM!');
    if (n < 0 && s < 0) return finite(-Math.ceil(Math.abs(n) / Math.abs(s)) * Math.abs(s));
    return finite(Math.ceil(n / s) * s);
  }),
  {
    name: 'CEILING.MATH',
    category: 'math',
    minArgs: 1,
    maxArgs: 3,
    signature: [['number', '[significance]', '[mode]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 1 || args.length > 3) return error('#VALUE!');
      const n = numArgOrDefault(args[0], 0, ctx);
      if (isError(n)) return n;
      const sig = numArgOrDefault(args[1], 1, ctx);
      if (isError(sig)) return sig;
      const mode = numArgOrDefault(args[2], 0, ctx);
      if (isError(mode)) return mode;
      if (sig === 0 || n === 0) return 0;
      const s = Math.abs(sig);
      if (n > 0) return finite(Math.ceil(n / s) * s);
      return mode !== 0 ? finite(-Math.ceil(Math.abs(n) / s) * s) : finite(-Math.floor(Math.abs(n) / s) * s);
    },
  },
  twoNums('FLOOR', [['number', 'significance']], (n, s) => {
    if (s === 0) return error('#DIV/0!');
    if (n > 0 && s < 0) return error('#NUM!');
    if (n < 0 && s < 0) return finite(-Math.floor(Math.abs(n) / Math.abs(s)) * Math.abs(s));
    return finite(Math.floor(n / s) * s);
  }),
  {
    name: 'FLOOR.MATH',
    category: 'math',
    minArgs: 1,
    maxArgs: 3,
    signature: [['number', '[significance]', '[mode]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 1 || args.length > 3) return error('#VALUE!');
      const n = numArgOrDefault(args[0], 0, ctx);
      if (isError(n)) return n;
      const sig = numArgOrDefault(args[1], 1, ctx);
      if (isError(sig)) return sig;
      const mode = numArgOrDefault(args[2], 0, ctx);
      if (isError(mode)) return mode;
      if (sig === 0 || n === 0) return 0;
      const s = Math.abs(sig);
      if (n > 0) return finite(Math.floor(n / s) * s);
      return mode !== 0 ? finite(-Math.floor(Math.abs(n) / s) * s) : finite(-Math.ceil(Math.abs(n) / s) * s);
    },
  },
  twoNums('MROUND', [['number', 'multiple']], (n, m) => {
    if (m === 0) return 0;
    if ((n > 0 && m < 0) || (n < 0 && m > 0)) return error('#NUM!');
    return finite(Math.round(n / m) * m);
  }),
  oneNum('EXP', n => finite(Math.exp(n))),
  oneNum('LN', n => n <= 0 ? error('#NUM!') : finite(Math.log(n))),
  {
    name: 'LOG',
    category: 'math',
    minArgs: 1,
    maxArgs: 2,
    signature: [['number', '[base]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 1 || args.length > 2) return error('#VALUE!');
      const x = numArgOrDefault(args[0], 0, ctx);
      if (isError(x)) return x;
      const base = numArgOrDefault(args[1], 10, ctx);
      if (isError(base)) return base;
      if (x <= 0 || base <= 0) return error('#NUM!');
      if (base === 1) return error('#DIV/0!');
      return finite(Math.log(x) / Math.log(base));
    },
  },
  oneNum('LOG10', n => n <= 0 ? error('#NUM!') : finite(Math.log10(n))),
  {
    name: 'PI',
    category: 'math',
    minArgs: 0,
    maxArgs: 0,
    signature: [[]],
    evaluate: args => args.length === 0 ? Math.PI : error('#VALUE!'),
  },
  oneNum('SIN', n => finite(Math.sin(n))),
  oneNum('COS', n => finite(Math.cos(n))),
  oneNum('TAN', n => finite(Math.tan(n))),
  oneNum('ASIN', n => Math.abs(n) > 1 ? error('#NUM!') : finite(Math.asin(n))),
  oneNum('ACOS', n => Math.abs(n) > 1 ? error('#NUM!') : finite(Math.acos(n))),
  oneNum('ATAN', n => finite(Math.atan(n))),
  twoNums('ATAN2', [['x_num', 'y_num']], (x, y) => x === 0 && y === 0 ? error('#DIV/0!') : finite(Math.atan2(y, x))),
  oneNum('DEGREES', n => finite((n * 180) / Math.PI), [['angle']]),
  oneNum('RADIANS', n => finite((n * Math.PI) / 180), [['angle']]),
  oneNum('FACT', n => {
    if (n < 0) return error('#NUM!');
    const k = Math.trunc(n);
    let prod = 1;
    for (let i = 2; i <= k; i++) {
      prod *= i;
      if (!Number.isFinite(prod)) return error('#NUM!');
    }
    return prod;
  }),
  twoNums('COMBIN', [['number', 'number_chosen']], (rawN, rawK) => {
    const n = Math.trunc(rawN);
    const k = Math.trunc(rawK);
    if (n < 0 || k < 0 || k > n) return error('#NUM!');
    const r = Math.min(k, n - k);
    let res = 1;
    for (let i = 1; i <= r; i++) {
      res = (res * (n - r + i)) / i;
      if (!Number.isFinite(res)) return error('#NUM!');
    }
    return Math.round(res);
  }),
  twoNums('PERMUT', [['number', 'number_chosen']], (rawN, rawK) => {
    const n = Math.trunc(rawN);
    const k = Math.trunc(rawK);
    if (n < 0 || k < 0 || k > n) return error('#NUM!');
    let res = 1;
    for (let i = 0; i < k; i++) {
      res *= n - i;
      if (!Number.isFinite(res)) return error('#NUM!');
    }
    return res;
  }),
  {
    name: 'GCD',
    category: 'math',
    minArgs: 1,
    maxArgs: 255,
    signature: [['number1', '[number2]'], true],
    evaluate(args, ctx): Scalar {
      const ints = collectWholeInts(args, ctx);
      if (isError(ints)) return ints;
      if (!ints.length) return 0;
      let g = ints[0]!;
      for (let i = 1; i < ints.length; i++) g = gcdPair(g, ints[i]!);
      return g;
    },
  },
  {
    name: 'LCM',
    category: 'math',
    minArgs: 1,
    maxArgs: 255,
    signature: [['number1', '[number2]'], true],
    evaluate(args, ctx): Scalar {
      const ints = collectWholeInts(args, ctx);
      if (isError(ints)) return ints;
      if (!ints.length) return 0;
      let res = ints[0]!;
      for (let i = 1; i < ints.length; i++) {
        const v = ints[i]!;
        if (res === 0 || v === 0) return 0;
        res = (res / gcdPair(res, v)) * v;
        if (!Number.isFinite(res)) return error('#NUM!');
      }
      return res;
    },
  },
  twoNums('QUOTIENT', [['numerator', 'denominator']], (n, d) => d === 0 ? error('#DIV/0!') : finite(Math.trunc(n / d))),
  oneNum('EVEN', n => {
    if (n === 0) return 0;
    const mag = Math.ceil(Math.abs(n) / 2) * 2;
    return finite(n < 0 ? -mag : mag);
  }),
  oneNum('ODD', n => {
    if (n === 0) return 1;
    let mag = Math.ceil(Math.abs(n));
    if (mag % 2 === 0) mag += 1;
    return finite(n < 0 ? -mag : mag);
  }),
  {
    name: 'MMULT',
    category: 'math',
    minArgs: 2,
    maxArgs: 2,
    signature: [['array1', 'array2']],
    evaluate(args, ctx): FormulaValue {
      if (args.length !== 2) return error('#VALUE!');
      const v1 = ctx.evaluate(args[0]!, true);
      const v2 = ctx.evaluate(args[1]!, true);
      if (isError(v1)) return v1;
      if (isError(v2)) return v2;
      const a = ctx.arrayOf(v1);
      const b = ctx.arrayOf(v2);
      if (!a || !b || a.columns !== b.rows) return error('#VALUE!');
      const ma = numericMatrix(a);
      if (isError(ma)) return ma;
      const mb = numericMatrix(b);
      if (isError(mb)) return mb;
      const cells: Scalar[] = new Array(a.rows * b.columns);
      for (let r = 0; r < a.rows; r++) for (let c = 0; c < b.columns; c++) {
        let sum = 0;
        for (let k = 0; k < a.columns; k++) sum += ma[r * a.columns + k]! * mb[k * b.columns + c]!;
        cells[r * b.columns + c] = finite(sum);
      }
      return arrayFromMatrix(a.rows, b.columns, cells);
    },
  },
  {
    name: 'TRANSPOSE',
    category: 'math',
    minArgs: 1,
    maxArgs: 1,
    signature: [['array']],
    evaluate(args, ctx): FormulaValue {
      if (args.length !== 1) return error('#VALUE!');
      const val = ctx.evaluate(args[0]!, true);
      if (isError(val)) return val;
      const arr = ctx.arrayOf(val);
      if (!arr) return error('#VALUE!');
      const cells: Scalar[] = new Array(arr.columns * arr.rows);
      for (let r = 0; r < arr.rows; r++) for (let c = 0; c < arr.columns; c++) {
        cells[c * arr.rows + r] = arr.at(r, c);
      }
      return arrayFromMatrix(arr.columns, arr.rows, cells);
    },
  },
  {
    name: 'SUMIF',
    category: 'math',
    minArgs: 2,
    maxArgs: 3,
    signature: [['range', 'criteria', '[sum_range]']],
    evaluate: (args, ctx) => conditional('SUMIF', args, ctx),
  },
  {
    name: 'SUMIFS',
    category: 'math',
    minArgs: 3,
    maxArgs: 255,
    signature: [['sum_range', 'criteria_range1', 'criteria1', '[criteria_range2]', '[criteria2]'], true],
    evaluate: (args, ctx) => multiConditional('SUMIFS', args, ctx),
  },
  {
    name: 'SUBTOTAL',
    category: 'math',
    minArgs: 2,
    maxArgs: 255,
    signature: [['function_num', 'ref1', '[ref2]'], true],
    evaluate: subtotal,
  },
  {
    name: 'AGGREGATE',
    category: 'math',
    minArgs: 3,
    maxArgs: 255,
    signature: [['function_num', 'options', 'ref1', '[ref2]'], true],
    evaluate: evaluateAggregate,
  },
  oneNum('SINH', n => finite(Math.sinh(n))),
  oneNum('COSH', n => finite(Math.cosh(n))),
  oneNum('TANH', n => finite(Math.tanh(n))),
  oneNum('ASINH', n => finite(Math.asinh(n))),
  oneNum('ACOSH', n => n < 1 ? error('#NUM!') : finite(Math.acosh(n))),
  oneNum('ATANH', n => Math.abs(n) >= 1 ? error('#NUM!') : finite(Math.atanh(n))),
  oneNum('CSC', n => recip(Math.sin(n))),
  oneNum('CSCH', n => recip(Math.sinh(n))),
  oneNum('SEC', n => recip(Math.cos(n))),
  oneNum('SECH', n => recip(Math.cosh(n))),
  oneNum('COT', n => Math.sin(n) === 0 ? error('#DIV/0!') : finite(Math.cos(n) / Math.sin(n))),
  oneNum('COTH', n => Math.sinh(n) === 0 ? error('#DIV/0!') : finite(1 / Math.tanh(n))),
  oneNum('ACOT', n => finite(Math.PI / 2 - Math.atan(n))),
  oneNum('ACOTH', n => Math.abs(n) <= 1 ? error('#NUM!') : finite(Math.atanh(1 / n))),
  oneNum('SQRTPI', n => n < 0 ? error('#NUM!') : finite(Math.sqrt(n * Math.PI))),
  oneNum('FACTDOUBLE', n => {
    const k = Math.trunc(n);
    if (k < -1) return error('#NUM!');
    if (k <= 1) return 1;
    let prod = 1;
    for (let i = k; i > 1; i -= 2) {
      prod *= i;
      if (!Number.isFinite(prod)) return error('#NUM!');
    }
    return prod;
  }),
  {
    name: 'MULTINOMIAL',
    category: 'math',
    minArgs: 1,
    maxArgs: 255,
    signature: [['number1', '[number2]'], true],
    evaluate(args, ctx): Scalar {
      if (!args.length || args.length > 255) return error('#VALUE!');
      const ints: number[] = [];
      for (const arg of args) {
        const val = ctx.evaluate(arg, true);
        if (isError(val)) return val;
        const arr = ctx.arrayOf(val);
        const count = arr ? arr.rows * arr.columns : 1;
        for (let i = 0; i < count; i++) {
          const cell = arr ? arr.at(Math.floor(i / arr.columns), i % arr.columns) : ctx.scalar(val);
          if (isError(cell)) return cell;
          if (cell === null || cell === '') continue;
          const num = ctx.number(cell);
          if (Number.isNaN(num)) return error('#VALUE!');
          if (!Number.isFinite(num)) return error('#NUM!');
          const k = Math.trunc(num);
          if (k < 0) return error('#NUM!');
          ints.push(k);
        }
      }
      if (!ints.length) return error('#NUM!');
      let res = 1;
      let sum = 0;
      for (const k of ints) {
        sum += k;
        const choice = combinRounded(sum, k);
        if (isError(choice)) return choice;
        res *= choice;
        if (!Number.isFinite(res)) return error('#NUM!');
      }
      return Math.round(res);
    },
  },
  twoNums('COMBINA', [['number', 'number_chosen']], (rawN, rawK) => {
    const n = Math.trunc(rawN);
    const k = Math.trunc(rawK);
    if (n < 0 || k < 0) return error('#NUM!');
    if ((n === 0 || n === 1) && k === 0) return 1;
    if (n === 0) return error('#NUM!');
    return combinRounded(n + k - 1, k);
  }),
  twoNums('PERMUTATIONA', [['number', 'number_chosen']], (rawN, rawK) => {
    const n = Math.trunc(rawN);
    const k = Math.trunc(rawK);
    if (n < 0 || k < 0) return error('#NUM!');
    if (k === 0 || n === 1) return 1;
    if (n === 0) return 0;
    return finite(Math.pow(n, k));
  }),
  {
    name: 'BASE',
    category: 'math',
    minArgs: 2,
    maxArgs: 3,
    signature: [['number', 'radix', '[min_length]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 2 || args.length > 3) return error('#VALUE!');
      const number = numArgOrDefault(args[0], 0, ctx);
      if (isError(number)) return number;
      const radix = numArgOrDefault(args[1], 0, ctx);
      if (isError(radix)) return radix;
      const width = numArgOrDefault(args[2], 0, ctx);
      if (isError(width)) return width;
      const n = Math.trunc(number);
      const base = Math.trunc(radix);
      const minLength = Math.trunc(width);
      if (n < 0 || n >= 2 ** 53) return error('#NUM!');
      if (base < 2 || base > 36 || minLength < 0 || minLength > 255) return error('#NUM!');
      const digits = n.toString(base).toUpperCase();
      if (digits.length > 255 || minLength > 255) return error('#NUM!');
      return minLength > digits.length ? '0'.repeat(minLength - digits.length) + digits : digits;
    },
  },
  {
    name: 'DECIMAL',
    category: 'math',
    minArgs: 2,
    maxArgs: 2,
    signature: [['text', 'radix']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 2) return error('#VALUE!');
      const raw = ctx.scalar(ctx.evaluate(args[0]!));
      if (isError(raw)) return raw;
      const radix = numArgOrDefault(args[1], 0, ctx);
      if (isError(radix)) return radix;
      const base = Math.trunc(radix);
      if (base < 2 || base > 36) return error('#NUM!');
      const text = ctx.text(raw).trim().toUpperCase();
      if (!text) return error('#NUM!');
      const alphabet = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ';
      let value = 0;
      for (const ch of text) {
        const digit = alphabet.indexOf(ch);
        if (digit < 0 || digit >= base) return error('#NUM!');
        value = value * base + digit;
        if (!Number.isFinite(value)) return error('#NUM!');
      }
      return value;
    },
  },
  {
    name: 'ARABIC',
    category: 'math',
    minArgs: 1,
    maxArgs: 1,
    signature: [['text']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 1) return error('#VALUE!');
      const raw = ctx.scalar(ctx.evaluate(args[0]!));
      if (isError(raw)) return raw;
      return parseArabicRoman(ctx.text(raw));
    },
  },
  {
    name: 'ROMAN',
    category: 'math',
    minArgs: 1,
    maxArgs: 2,
    signature: [['number', '[form]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 1 || args.length > 2) return error('#VALUE!');
      const number = numArgOrDefault(args[0], 0, ctx);
      if (isError(number)) return number;
      const form = numArgOrDefault(args[1], 0, ctx);
      if (isError(form)) return form;
      const n = Math.trunc(number);
      const style = Math.trunc(form);
      if (n < 0 || n > 3999 || style < 0 || style > 4) return error('#VALUE!');
      if (n === 0) return '';
      let rest = n;
      let out = '';
      for (const [value, glyph] of romanTokens(style)) {
        while (rest >= value) {
          out += glyph;
          rest -= value;
        }
      }
      return out;
    },
  },
  {
    name: 'SERIESSUM',
    category: 'math',
    minArgs: 4,
    maxArgs: 4,
    signature: [['x', 'n', 'm', 'coefficients']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 4) return error('#VALUE!');
      const x = numArgOrDefault(args[0], 0, ctx);
      if (isError(x)) return x;
      const n = numArgOrDefault(args[1], 0, ctx);
      if (isError(n)) return n;
      const m = numArgOrDefault(args[2], 0, ctx);
      if (isError(m)) return m;
      const raw = ctx.evaluate(args[3]!, true);
      if (isError(raw)) return raw;
      const arr = ctx.arrayOf(raw);
      if (!arr) return error('#VALUE!');
      let sum = 0;
      const count = arr.rows * arr.columns;
      for (let i = 0; i < count; i++) {
        const cell = arr.at(Math.floor(i / arr.columns), i % arr.columns);
        if (isError(cell)) return cell;
        const coeff = cell === null || cell === '' ? 0 : ctx.number(cell);
        if (Number.isNaN(coeff)) return error('#VALUE!');
        if (!Number.isFinite(coeff)) return error('#NUM!');
        const term = coeff * Math.pow(x, n + i * m);
        if (!Number.isFinite(term)) return error('#NUM!');
        sum += term;
      }
      return finite(sum);
    },
  },
  sumX('SUMX2MY2', (x, y) => x * x - y * y),
  sumX('SUMX2PY2', (x, y) => x * x + y * y),
  sumX('SUMXMY2', (x, y) => (x - y) * (x - y)),
  preciseSpec('CEILING.PRECISE', 'ceil'),
  preciseSpec('FLOOR.PRECISE', 'floor'),
  preciseSpec('ISO.CEILING', 'ceil'),
  {
    name: 'MUNIT',
    category: 'math',
    minArgs: 1,
    maxArgs: 1,
    signature: [['dimension']],
    evaluate(args, ctx): FormulaValue {
      if (args.length !== 1) return error('#VALUE!');
      const n = numArgOrDefault(args[0], 0, ctx);
      if (isError(n)) return n;
      const size = Math.trunc(n);
      if (size < 1) return error('#VALUE!');
      if (size > 100_000 || size * size > 100_000) return error('#NUM!');
      const cells = new Array<Scalar>(size * size).fill(0);
      for (let i = 0; i < size; i++) cells[i * size + i] = 1;
      return arrayFromMatrix(size, size, cells);
    },
  },
  {
    name: 'MDETERM',
    category: 'math',
    minArgs: 1,
    maxArgs: 1,
    signature: [['array']],
    evaluate(args, ctx): Scalar {
      const matrix = squareMatrix(args, ctx);
      if (isError(matrix)) return matrix;
      if (matrix.n === 1) return finite(matrix.values[0] ?? 0);
      const solved = solveSquare(matrix.values, matrix.n);
      if (solved === 'singular') return 0;
      return finite(solved.det);
    },
  },
  {
    name: 'MINVERSE',
    category: 'math',
    minArgs: 1,
    maxArgs: 1,
    signature: [['array']],
    evaluate(args, ctx): FormulaValue {
      const matrix = squareMatrix(args, ctx);
      if (isError(matrix)) return matrix;
      const solved = solveSquare(matrix.values, matrix.n);
      if (solved === 'singular') return error('#NUM!');
      const cells = solved.inverse.map(value => finite(value));
      if (cells.some(isError)) return error('#NUM!');
      return arrayFromMatrix(matrix.n, matrix.n, cells);
    },
  },
];

function sumX(name: string, combine: (x: number, y: number) => number): FunctionSpec {
  return {
    name,
    category: 'math',
    minArgs: 2,
    maxArgs: 2,
    signature: [['array_x', 'array_y']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 2) return error('#VALUE!');
      const left = ctx.evaluate(args[0]!, true);
      const right = ctx.evaluate(args[1]!, true);
      if (isError(left)) return left;
      if (isError(right)) return right;
      const a = ctx.arrayOf(left);
      const b = ctx.arrayOf(right);
      if (!a || !b) return error('#VALUE!');
      const aCount = a.rows * a.columns;
      const bCount = b.rows * b.columns;
      if (aCount !== bCount) return error('#N/A');
      let total = 0;
      for (let i = 0; i < aCount; i++) {
        const x = a.at(Math.floor(i / a.columns), i % a.columns);
        const y = b.at(Math.floor(i / b.columns), i % b.columns);
        if (isError(x)) return x;
        if (isError(y)) return y;
        if (typeof x !== 'number' || typeof y !== 'number') continue;
        const term = combine(x, y);
        if (!Number.isFinite(term)) return error('#NUM!');
        total += term;
      }
      return finite(total);
    },
  };
}

function preciseSpec(name: string, toward: 'ceil' | 'floor'): FunctionSpec {
  return {
    name,
    category: 'math',
    minArgs: 1,
    maxArgs: 2,
    signature: [['number', '[significance]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 1 || args.length > 2) return error('#VALUE!');
      const n = numArgOrDefault(args[0], 0, ctx);
      if (isError(n)) return n;
      const significance = numArgOrDefault(args[1], 1, ctx);
      if (isError(significance)) return significance;
      return preciseMultiple(n, significance, toward);
    },
  };
}

function squareMatrix(args: readonly FormulaExpression[], ctx: FunctionContext): { n: number; values: number[] } | FormulaError {
  if (args.length !== 1) return error('#VALUE!');
  const val = ctx.evaluate(args[0]!, true);
  if (isError(val)) return val;
  const arr = ctx.arrayOf(val);
  if (!arr || arr.rows !== arr.columns || arr.rows < 1) return error('#VALUE!');
  if (arr.rows * arr.columns > 100_000) return error('#NUM!');
  const values = numericMatrix(arr);
  if (isError(values)) return values;
  return { n: arr.rows, values };
}
