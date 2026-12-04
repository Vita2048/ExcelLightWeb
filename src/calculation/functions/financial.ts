import type { FormulaExpression } from '../../core/formula-references';
import { arrayValues, error, finite, isArray, isError, isOmitted, isRange, type FormulaError, type Scalar } from '../formula-values';
import {
  actualCouponDays, addMonths, badCoupon, bondDays, cmp, couponDate, couponDays, coupons, daysBetween,
  daysInMonth, euro360, isLeapYear, normalDays, periodOf, serialOfYmd, us360, validBasis, validDateSerial,
  validFrequency, yearFrac, yearLength, ymd, type Ymd,
} from './financial-dates';
import { collectNumbers, evaluateScalarArgs } from './helpers';
import type { FunctionContext, FunctionSpec } from './types';

function numOrDefault(expr: FormulaExpression | undefined, fallback: number, ctx: FunctionContext): number | FormulaError {
  if (!expr) return fallback;
  const val = ctx.evaluate(expr);
  if (isOmitted(val)) return fallback;
  const s = ctx.scalar(val);
  if (isError(s)) return s;
  const n = ctx.number(s);
  return Number.isNaN(n) ? error('#VALUE!') : Number.isFinite(n) ? n : error('#NUM!');
}

function pmtCalc(rate: number, nper: number, pv: number, fv: number, type: number): number {
  if (rate === 0) return -(pv + fv) / nper;
  const pow = (1 + rate) ** nper;
  return -((fv + pv * pow) * rate) / ((1 + rate * type) * (pow - 1));
}

function fvCalc(rate: number, nper: number, pmt: number, pv: number, type: number): number {
  if (rate === 0) return -(pv + pmt * nper);
  const pow = (1 + rate) ** nper;
  return -(pv * pow + (pmt * (1 + rate * type) * (pow - 1)) / rate);
}

function tvmValue(rate: number, nper: number, pmt: number, pv: number, fv: number, type: number): number {
  if (Math.abs(rate) < 1e-12) return pv + pmt * nper + fv;
  const pow = (1 + rate) ** nper;
  return pv * pow + (pmt * (1 + rate * type) * (pow - 1)) / rate + fv;
}

function collectSeries(expr: FormulaExpression, ctx: FunctionContext): number[] | FormulaError {
  const val = ctx.evaluate(expr, true);
  if (isError(val)) return val;
  const nums: number[] = [];
  const push = (s: Scalar): FormulaError | undefined => {
    if (isError(s)) return s;
    if (typeof s === 'number') nums.push(s);
    return undefined;
  };
  if (isRange(val)) {
    for (const r of val) for (const item of ctx.values(r)) {
      const err = push(item);
      if (err) return err;
    }
  } else if (isArray(val)) {
    for (const item of arrayValues(val)) {
      const err = push(item);
      if (err) return err;
    }
  } else {
    const err = push(ctx.scalar(val));
    if (err) return err;
  }
  return nums;
}

function checkCashFlows(flows: readonly number[]): boolean {
  return flows.some(v => v > 0) && flows.some(v => v < 0);
}

function numberArgs(
  args: readonly FormulaExpression[],
  ctx: FunctionContext,
  defaults: readonly (number | undefined)[],
  emptyUsesDefault: readonly number[] = [],
): number[] | FormulaError {
  const out: number[] = [];
  for (let i = 0; i < defaults.length; i++) {
    const expression = args[i];
    if (!expression) {
      out.push(defaults[i] ?? 0);
      continue;
    }
    const raw = ctx.evaluate(expression);
    if (isOmitted(raw)) {
      // An explicitly empty argument is normally zero; par in the accrual functions keeps its default.
      out.push(emptyUsesDefault.includes(i) ? defaults[i] ?? 0 : 0);
      continue;
    }
    const value = ctx.scalar(raw);
    if (isError(value)) return value;
    const n = ctx.number(value);
    if (Number.isNaN(n)) return error('#VALUE!');
    if (!Number.isFinite(n)) return error('#NUM!');
    out.push(n);
  }
  return out;
}

/** A root of a decreasing function: Newton with a numeric slope, bisection as the fallback. */
function solveDecreasing(f: (x: number) => number, guess: number, lo: number): number | null {
  let x = guess;
  for (let k = 0; k < 100; k++) {
    const y = f(x);
    if (!Number.isFinite(y)) break;
    const h = Math.max(1e-6, Math.abs(x) * 1e-6);
    const slope = (f(x + h) - y) / h;
    if (!(slope < 0)) break;
    const next = Math.max((x + lo) / 2, x - y / slope);
    if (Math.abs(next - x) < 1e-14 * Math.max(1, Math.abs(x))) {
      if (Math.abs(f(next)) <= 1e-7) return next;
      break;
    }
    x = next;
  }
  let a = lo;
  let b = Math.max(1, guess);
  while (f(b) > 0 && b < 1e10) b *= 2;
  if (!(f(a) >= 0) || f(b) > 0) return null;
  for (let k = 0; k < 200 && b - a > 1e-15 * Math.max(1, Math.abs(b)); k++) {
    const m = (a + b) / 2;
    if (f(m) > 0) a = m;
    else b = m;
  }
  return (a + b) / 2;
}

interface BondSchedule {
  readonly n: number;
  readonly e: number;
  readonly a: number;
  readonly dsc: number;
}

function bondSchedule(settlement: number, maturity: number, frequency: number, basis: number): BondSchedule {
  const c = coupons(settlement, maturity, frequency);
  return { n: c.n, ...bondDays(c, basis, frequency) };
}

/** Price per 100 at `yld`, discounts from settlement less accrued interest. */
function bondPrice(s: BondSchedule, rate: number, yld: number, redemption: number, frequency: number): number {
  const coupon = (100 * rate) / frequency;
  if (s.n === 1) return (redemption + coupon) / (1 + ((s.dsc / s.e) * yld) / frequency) - (coupon * s.a) / s.e;
  const v = 1 + yld / frequency;
  let p = redemption / v ** (s.n - 1 + s.dsc / s.e);
  for (let k = 1; k <= s.n; k++) p += coupon / v ** (k - 1 + s.dsc / s.e);
  return p - (coupon * s.a) / s.e;
}

function macaulayDuration(settlement: number, maturity: number, rate: number, yld: number, frequency: number, basis: number): number {
  const c = coupons(settlement, maturity, frequency);
  const { e, dsc } = bondDays(c, basis, frequency);
  const v = 1 + yld / frequency;
  let pv = 0;
  let weighted = 0;
  for (let k = 1; k <= c.n; k++) {
    const t = k - 1 + dsc / e;
    const cf = (100 * rate) / frequency + (k === c.n ? 100 : 0);
    pv += cf / v ** t;
    weighted += (t * cf) / v ** t;
  }
  return weighted / pv / frequency;
}

/** A coupon date ACCRINT steps month by month, keeping the anchor's day within the month. */
function shiftCoupon(x: Ymd, months: number, eom: boolean): Ymd {
  const t = addMonths(x.y, x.m, months);
  const last = daysInMonth(t.y, t.m);
  return { y: t.y, m: t.m, d: eom ? last : Math.min(x.d, last) };
}

/** ACCRINT's coupon periods, counted backwards from first_interest as Excel does. */
function accruedPeriods(issue: number, first: number, settlement: number, frequency: number, basis: number, calc: boolean): number {
  const months = 12 / frequency;
  const fi = ymd(first);
  const iss = ymd(issue);
  const st = ymd(settlement);
  const eom = fi.d === daysInMonth(fi.y, fi.m);
  const days = (a: Ymd, b: Ymd) => basis === 0 ? us360(a, b, false) : basis === 4 ? euro360(a, b) : serialOfYmd(b) - serialOfYmd(a);
  const regular = shiftCoupon(fi, -months, eom);
  let pcd = regular;
  if (cmp(st, fi) > 0) for (let q = fi; cmp(q, st) < 0; q = shiftCoupon(q, months, eom)) pcd = q;
  const ncd = cmp(st, fi) > 0 ? shiftCoupon(pcd, months, eom) : fi;
  let sum = days(cmp(iss, pcd) > 0 ? iss : pcd, st) /
    (basis === 1 ? serialOfYmd(ncd) - serialOfYmd(pcd) : normalDays(basis, frequency));
  if (!calc && cmp(st, fi) > 0) return sum;
  for (let end = pcd; cmp(end, iss) > 0;) {
    const start = shiftCoupon(end, -months, eom);
    if (cmp(iss, start) <= 0) sum += calc ? 1 : 0;
    else if (serialOfYmd(start) < 0) return 0;
    else sum += days(iss, end) /
      (basis === 0 ? us360(start, end, true) : basis === 2 || basis === 3 ? normalDays(basis, frequency) : days(start, end));
    end = start;
  }
  return sum;
}

function ddb(cost: number, salvage: number, life: number, period: number, factor: number): number {
  let rate = factor / life;
  let before: number;
  if (rate >= 1) {
    rate = 1;
    before = period === 1 ? cost : 0;
  } else before = cost * (1 - rate) ** (period - 1);
  const after = cost * (1 - rate) ** period;
  return Math.max(0, after < salvage ? before - salvage : before - after);
}

/** VDB: declining balance, switching to even depreciation once that is larger. */
function vdb(cost: number, salvage: number, life: number, start: number, end: number, factor: number, noSwitch: boolean): number {
  if (cost <= salvage) return 0;
  if (noSwitch) {
    const s0 = Math.floor(start);
    const e0 = Math.ceil(end);
    let sum = 0;
    for (let i = s0 + 1; i <= e0; i++) {
      const d = ddb(cost, salvage, life, i, factor);
      sum += i === s0 + 1 ? d * (Math.min(end, s0 + 1) - start) : i === e0 ? d * (end + 1 - e0) : d;
    }
    return sum;
  }
  const rate = factor / life;
  const frac = start - Math.floor(start);
  const at = (k: number) => (k === 0 ? 0 : frac ? frac + k - 1 : k);
  const first = frac ? Math.floor(start) + 1 : start;
  let left = cost - salvage;
  let even = 0;
  let sum = 0;
  for (let k = 0; at(k) < end; k++) {
    const t = at(k);
    let amount = even;
    if (!even) {
      const declined = rate >= 1 ? left : (left + salvage) * rate;
      if (rate < 1 && left / (life - t) > declined) even = amount = left / (life - t);
      else amount = Math.min(declined, left);
    }
    const part = amount * (Math.min(at(k + 1), end) - t);
    left -= part;
    if (k >= first) sum += part;
  }
  return sum;
}

const amortizationCoefficient = (life: number) => (life <= 2 ? NaN : life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5);
const roundToInteger = (x: number) => Math.sign(x) * Math.round(Math.abs(x));
const badAmortizationBasis = (basis: number) => !validBasis(basis) || basis === 2;

/** The French methods' first period: the year fraction to the first period's end, or a full year when it is zero. */
function firstAmortizationPeriod(purchased: number, first: number, basis: number): number {
  const p = Math.trunc(purchased);
  const f1 = Math.trunc(first);
  const f = basis === 1
    ? (f1 - p) / (isLeapYear(ymd(p).y) ? 366 : 365)
    : yearFrac(p, f1, basis);
  return f === 0 ? 1 : f;
}

function oddFirstTerms(settlement: number, maturity: number, issue: number, first: number, frequency: number, basis: number) {
  const f1 = ymd(first);
  const iss = ymd(issue);
  const settle = ymd(settlement);
  const q = (k: number) => couponDate(f1, k, frequency);
  const n = periodOf(f1, ymd(maturity), frequency);
  const ki = periodOf(f1, iss, frequency);
  const ks = periodOf(f1, settle, frequency);
  let odd = 0;
  let accrued = 0;
  for (let k = ki; k < 0; k++) {
    const nl = normalPeriod(q(k), q(k + 1), basis, frequency);
    const from = cmp(iss, q(k)) > 0 ? iss : q(k);
    odd += cmp(from, q(k)) === 0 ? 1 : daysBetween(from, q(k + 1), basis) / nl;
    if (k <= ks) accrued += daysBetween(from, cmp(settle, q(k + 1)) < 0 ? settle : q(k + 1), basis) / nl;
  }
  const t = -(ks + 1) + daysBetween(settle, q(ks + 1), basis) / normalPeriod(q(ks), q(ks + 1), basis, frequency);
  return { n, odd, accrued, t };
}

function normalPeriod(q0: Ymd, q1: Ymd, basis: number, frequency: number, actual = basis === 1): number {
  return actual ? daysBetween(q0, q1, 1) : normalDays(basis, frequency);
}

function oddFirstPrice(terms: ReturnType<typeof oddFirstTerms>, rate: number, yld: number, redemption: number, frequency: number): number {
  const coupon = (100 * rate) / frequency;
  const v = 1 + yld / frequency;
  let p = (coupon * terms.odd) / v ** terms.t + redemption / v ** (terms.t + terms.n);
  for (let j = 1; j <= terms.n; j++) p += coupon / v ** (terms.t + j);
  return p - coupon * terms.accrued;
}

function oddLastTerms(settlement: number, maturity: number, last: number, frequency: number, basis: number) {
  const l = ymd(last);
  const settle = ymd(settlement);
  const mat = ymd(maturity);
  let dc = 0;
  let a = 0;
  let dsc = 0;
  for (let k = 0; cmp(couponDate(l, k, frequency, false), mat) < 0; k++) {
    const q0 = couponDate(l, k, frequency, false);
    const q1 = couponDate(l, k + 1, frequency, false);
    const nl = normalPeriod(q0, q1, basis, frequency, basis >= 1 && basis <= 3);
    const end = cmp(q1, mat) < 0 ? q1 : mat;
    dc += daysBetween(q0, end, basis) / nl;
    if (cmp(settle, q0) > 0) a += daysBetween(q0, cmp(settle, end) < 0 ? settle : end, basis) / nl;
    if (cmp(settle, end) < 0) dsc += daysBetween(cmp(settle, q0) > 0 ? settle : q0, end, basis) / nl;
  }
  return { dc, a, dsc };
}

const before1900 = (date: number, anchor: number, frequency: number) => coupons(date, anchor, frequency).early;

function oddFirstInvalid(settlement: number, maturity: number, issue: number, first: number, frequency: number, basis: number): boolean {
  const s = validDateSerial(settlement);
  const m = validDateSerial(maturity);
  const i = validDateSerial(issue);
  const f = validDateSerial(first);
  if (s === null || m === null || i === null || f === null) return true;
  return !validFrequency(frequency) || !validBasis(basis) ||
    !(i <= s && s < f && f < m) || before1900(i, f, frequency);
}

function oddLastInvalid(settlement: number, maturity: number, last: number, frequency: number, basis: number): boolean {
  const s = validDateSerial(settlement);
  const m = validDateSerial(maturity);
  const l = validDateSerial(last);
  if (s === null || m === null || l === null) return true;
  return !validFrequency(frequency) || !validBasis(basis) || !(l < s && s < m);
}

/** Treasury bills settle before maturity, in at most a year, on a positive amount. */
function tbillDays(settlement: number, maturity: number, amount: number): number | FormulaError {
  const setDay = validDateSerial(settlement);
  const matDay = validDateSerial(maturity);
  if (setDay === null || matDay === null) return error('#NUM!');
  const s = ymd(setDay);
  const yearOn = serialOfYmd({ y: s.y + 1, m: s.m, d: s.d });
  if (amount <= 0 || setDay >= matDay || matDay > yearOn) return error('#NUM!');
  return matDay - setDay;
}

function interestPayment(rate: number, per: number, nper: number, pv: number, fv: number, type: number): number {
  if (rate === 0 || (type === 1 && per === 1)) return 0;
  const raw = fvCalc(rate, per - 1, pmtCalc(rate, nper, pv, fv, type), pv, type) * rate;
  return type === 1 ? raw / (1 + rate) : raw;
}

function cumulativePayment(rate: number, nper: number, pv: number, start: number, end: number, type: number, principalOnly: boolean): Scalar {
  const a = Math.trunc(start);
  const b = Math.trunc(end);
  const t = Math.trunc(type);
  if (rate <= 0 || nper <= 0 || pv <= 0 || a < 1 || b < a || b > nper || (t !== 0 && t !== 1)) return error('#NUM!');
  const p = pmtCalc(rate, nper, pv, 0, t);
  if (!principalOnly) {
    let interest = 0;
    for (let k = a; k <= b; k++) interest += interestPayment(rate, k, nper, pv, 0, t);
    return finite(interest);
  }
  // Excel's geometric sum avoids the drift of adding each period's principal
  const first = t && a === 1 ? p : 0;
  const from = a + (first ? 1 : 0);
  const unit = (-pv * rate) / ((1 + rate) ** nper - 1);
  const principal = first + (from > b ? 0 : (unit * (1 + rate) ** (from - 1 - t) * ((1 + rate) ** (b - from + 1) - 1)) / rate);
  return finite(principal);
}

function discountSecurity(
  settlement: number,
  maturity: number,
  a: number,
  b: number,
  basis: number,
  answer: (years: number) => number,
): Scalar {
  const s = validDateSerial(settlement);
  const m = validDateSerial(maturity);
  if (s === null || m === null || s >= m || !validBasis(basis) || a <= 0 || b <= 0) return error('#NUM!');
  return finite(answer(yearFrac(s, m, basis)));
}

/** Interest from issue to maturity: on basis 1 every span is divided by the year of issue to settlement. */
function atMaturityTerms(settlement: number, maturity: number, issue: number, basis: number) {
  const s = Math.trunc(settlement);
  const m = Math.trunc(maturity);
  const i = Math.trunc(issue);
  if (basis !== 1) {
    return {
      dim: yearFrac(i, m, basis),
      a: yearFrac(i, s, basis),
      dsm: yearFrac(s, m, basis),
    };
  }
  const year = yearLength(i, s);
  return {
    dim: (m - i) / year,
    a: (s - i) / year,
    dsm: (m - s) / year,
  };
}

/** Powers of ten DOLLARDE and DOLLARFR shift by. */
function powerOfTen(fraction: number): number {
  let p = 1;
  while (p < fraction) p *= 10;
  return p;
}

function collectSchedule(expr: FormulaExpression, ctx: FunctionContext): number[] | FormulaError {
  const val = ctx.evaluate(expr, true);
  if (isError(val)) return val;
  const rates: number[] = [];
  const push = (item: Scalar): FormulaError | undefined => {
    if (isError(item)) return item;
    if (item === null) {
      rates.push(0);
      return undefined;
    }
    if (typeof item !== 'number') return error('#VALUE!');
    rates.push(item);
    return undefined;
  };
  if (isRange(val)) {
    for (const r of val) for (const item of ctx.values(r)) {
      const err = push(item);
      if (err) return err;
    }
  } else if (isArray(val)) {
    for (const item of arrayValues(val)) {
      const err = push(item);
      if (err) return err;
    }
  } else {
    const err = push(ctx.scalar(val));
    if (err) return err;
  }
  return rates;
}

export const financialFunctions: readonly FunctionSpec[] = [
  {
    name: 'PMT',
    category: 'financial',
    minArgs: 3,
    maxArgs: 5,
    signature: [['rate', 'nper', 'pv', '[fv]', '[type]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 5) return error('#VALUE!');
      const rate = numOrDefault(args[0], 0, ctx);
      const nper = numOrDefault(args[1], 0, ctx);
      const pv = numOrDefault(args[2], 0, ctx);
      const fv = numOrDefault(args[3], 0, ctx);
      const type = numOrDefault(args[4], 0, ctx);
      if (isError(rate)) return rate;
      if (isError(nper)) return nper;
      if (isError(pv)) return pv;
      if (isError(fv)) return fv;
      if (isError(type)) return type;
      const t = type !== 0 ? 1 : 0;
      if (nper === 0 || (rate <= -1 && rate !== 0)) return error('#NUM!');
      return finite(pmtCalc(rate, nper, pv, fv, t));
    },
  },
  {
    name: 'PV',
    category: 'financial',
    minArgs: 3,
    maxArgs: 5,
    signature: [['rate', 'nper', 'pmt', '[fv]', '[type]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 5) return error('#VALUE!');
      const rate = numOrDefault(args[0], 0, ctx);
      const nper = numOrDefault(args[1], 0, ctx);
      const pmt = numOrDefault(args[2], 0, ctx);
      const fv = numOrDefault(args[3], 0, ctx);
      const type = numOrDefault(args[4], 0, ctx);
      if (isError(rate)) return rate;
      if (isError(nper)) return nper;
      if (isError(pmt)) return pmt;
      if (isError(fv)) return fv;
      if (isError(type)) return type;
      const t = type !== 0 ? 1 : 0;
      if (rate === -1) return error('#DIV/0!');
      if (rate === 0) return finite(-(fv + pmt * nper));
      const pow = (1 + rate) ** nper;
      if (!Number.isFinite(pow) || pow === 0) return error('#NUM!');
      return finite(-(fv + (pmt * (1 + rate * t) * (pow - 1)) / rate) / pow);
    },
  },
  {
    name: 'FV',
    category: 'financial',
    minArgs: 3,
    maxArgs: 5,
    signature: [['rate', 'nper', 'pmt', '[pv]', '[type]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 5) return error('#VALUE!');
      const rate = numOrDefault(args[0], 0, ctx);
      const nper = numOrDefault(args[1], 0, ctx);
      const pmt = numOrDefault(args[2], 0, ctx);
      const pv = numOrDefault(args[3], 0, ctx);
      const type = numOrDefault(args[4], 0, ctx);
      if (isError(rate)) return rate;
      if (isError(nper)) return nper;
      if (isError(pmt)) return pmt;
      if (isError(pv)) return pv;
      if (isError(type)) return type;
      const t = type !== 0 ? 1 : 0;
      return finite(fvCalc(rate, nper, pmt, pv, t));
    },
  },
  {
    name: 'NPV',
    category: 'financial',
    minArgs: 2,
    maxArgs: 255,
    signature: [['rate', 'value1', '[value2]'], true],
    evaluate(args, ctx): Scalar {
      if (args.length < 2) return error('#VALUE!');
      const rate = numOrDefault(args[0], 0, ctx);
      if (isError(rate)) return rate;
      if (rate <= -1) return error('#DIV/0!');
      const flows = collectNumbers(args.slice(1), ctx);
      if (isError(flows)) return flows;
      let sum = 0;
      for (let i = 0; i < flows.length; i++) sum += flows[i]! / (1 + rate) ** (i + 1);
      return finite(sum);
    },
  },
  {
    name: 'XNPV',
    category: 'financial',
    minArgs: 3,
    maxArgs: 3,
    signature: [['rate', 'values', 'dates']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 3) return error('#VALUE!');
      const rate = numOrDefault(args[0], 0, ctx);
      if (isError(rate)) return rate;
      if (rate <= -1) return error('#NUM!');
      const vals = collectSeries(args[1]!, ctx);
      if (isError(vals)) return vals;
      const dates = collectSeries(args[2]!, ctx);
      if (isError(dates)) return dates;
      if (vals.length !== dates.length || !vals.length) return error('#NUM!');
      const d0 = dates[0]!;
      let sum = 0;
      for (let i = 0; i < vals.length; i++) {
        if (dates[i]! < d0) return error('#NUM!');
        sum += vals[i]! / (1 + rate) ** ((dates[i]! - d0) / 365);
      }
      return finite(sum);
    },
  },
  {
    name: 'IRR',
    category: 'financial',
    minArgs: 1,
    maxArgs: 2,
    signature: [['values', '[guess]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 1 || args.length > 2) return error('#VALUE!');
      const flows = collectSeries(args[0]!, ctx);
      if (isError(flows)) return flows;
      const guess = numOrDefault(args[1], 0.1, ctx);
      if (isError(guess)) return guess;
      if (!checkCashFlows(flows)) return error('#NUM!');

      let r = guess;
      for (let iter = 0; iter < 100; iter++) {
        if (r <= -1) return error('#NUM!');
        let f = 0, df = 0;
        for (let i = 0; i < flows.length; i++) {
          const factor = (1 + r) ** i;
          f += flows[i]! / factor;
          if (i > 0) df -= (i * flows[i]!) / ((1 + r) ** (i + 1));
        }
        if (Math.abs(f) < 1e-12) return finite(r);
        if (!Number.isFinite(df) || df === 0) return error('#NUM!');
        const next = r - f / df;
        if (Math.abs(next - r) < 1e-12) return finite(next);
        r = next;
      }
      return error('#NUM!');
    },
  },
  {
    name: 'XIRR',
    category: 'financial',
    minArgs: 2,
    maxArgs: 3,
    signature: [['values', 'dates', '[guess]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 2 || args.length > 3) return error('#VALUE!');
      const flows = collectSeries(args[0]!, ctx);
      if (isError(flows)) return flows;
      const dates = collectSeries(args[1]!, ctx);
      if (isError(dates)) return dates;
      const guess = numOrDefault(args[2], 0.1, ctx);
      if (isError(guess)) return guess;
      if (flows.length !== dates.length || !checkCashFlows(flows)) return error('#NUM!');
      const d0 = dates[0]!;
      for (const d of dates) if (d < d0) return error('#NUM!');

      let r = guess;
      for (let iter = 0; iter < 100; iter++) {
        if (r <= -1) return error('#NUM!');
        let f = 0, df = 0;
        for (let i = 0; i < flows.length; i++) {
          const exp = (dates[i]! - d0) / 365;
          f += flows[i]! / (1 + r) ** exp;
          if (exp !== 0) df -= (exp * flows[i]!) / (1 + r) ** (exp + 1);
        }
        if (Math.abs(f) < 1e-12) return finite(r);
        if (!Number.isFinite(df) || df === 0) return error('#NUM!');
        const next = r - f / df;
        if (Math.abs(next - r) < 1e-12) return finite(next);
        r = next;
      }
      return error('#NUM!');
    },
  },
  {
    name: 'RATE',
    category: 'financial',
    minArgs: 3,
    maxArgs: 6,
    signature: [['nper', 'pmt', 'pv', '[fv]', '[type]', '[guess]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 6) return error('#VALUE!');
      const nper = numOrDefault(args[0], 0, ctx);
      const pmt = numOrDefault(args[1], 0, ctx);
      const pv = numOrDefault(args[2], 0, ctx);
      const fv = numOrDefault(args[3], 0, ctx);
      const type = numOrDefault(args[4], 0, ctx);
      const guess = numOrDefault(args[5], 0.1, ctx);
      if (isError(nper)) return nper;
      if (isError(pmt)) return pmt;
      if (isError(pv)) return pv;
      if (isError(fv)) return fv;
      if (isError(type)) return type;
      if (isError(guess)) return guess;
      if (nper <= 0) return error('#NUM!');
      const t = type !== 0 ? 1 : 0;

      let r = guess;
      for (let iter = 0; iter < 100; iter++) {
        if (r <= -1) return error('#NUM!');
        const f = tvmValue(r, nper, pmt, pv, fv, t);
        if (Math.abs(f) < 1e-7) return finite(r);
        const h = Math.max(1e-6, Math.abs(r) * 1e-6);
        const df = (tvmValue(r + h, nper, pmt, pv, fv, t) - f) / h;
        if (!Number.isFinite(df) || df === 0) return error('#NUM!');
        const next = r - f / df;
        if (Math.abs(next - r) < 1e-7) return finite(next);
        r = next;
      }
      return error('#NUM!');
    },
  },
  {
    name: 'NPER',
    category: 'financial',
    minArgs: 3,
    maxArgs: 5,
    signature: [['rate', 'pmt', 'pv', '[fv]', '[type]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 5) return error('#VALUE!');
      const rate = numOrDefault(args[0], 0, ctx);
      const pmt = numOrDefault(args[1], 0, ctx);
      const pv = numOrDefault(args[2], 0, ctx);
      const fv = numOrDefault(args[3], 0, ctx);
      const type = numOrDefault(args[4], 0, ctx);
      if (isError(rate)) return rate;
      if (isError(pmt)) return pmt;
      if (isError(pv)) return pv;
      if (isError(fv)) return fv;
      if (isError(type)) return type;
      const t = type !== 0 ? 1 : 0;
      if (rate <= -1) return error('#NUM!');
      if (rate === 0) return pmt === 0 ? error('#DIV/0!') : finite(-(pv + fv) / pmt);
      const z = (pmt * (1 + rate * t)) / rate;
      const ratio = (z - fv) / (z + pv);
      if (ratio <= 0) return error('#NUM!');
      return finite(Math.log(ratio) / Math.log(1 + rate));
    },
  },
  {
    name: 'IPMT',
    category: 'financial',
    minArgs: 4,
    maxArgs: 6,
    signature: [['rate', 'per', 'nper', 'pv', '[fv]', '[type]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 4 || args.length > 6) return error('#VALUE!');
      const rate = numOrDefault(args[0], 0, ctx);
      const per = numOrDefault(args[1], 0, ctx);
      const nper = numOrDefault(args[2], 0, ctx);
      const pv = numOrDefault(args[3], 0, ctx);
      const fv = numOrDefault(args[4], 0, ctx);
      const type = numOrDefault(args[5], 0, ctx);
      if (isError(rate)) return rate;
      if (isError(per)) return per;
      if (isError(nper)) return nper;
      if (isError(pv)) return pv;
      if (isError(fv)) return fv;
      if (isError(type)) return type;
      const t = type !== 0 ? 1 : 0;
      if (per < 1 || per > nper || nper <= 0 || rate <= -1) return error('#NUM!');
      if (rate === 0 || (t === 1 && per === 1)) return 0;
      const pmt = pmtCalc(rate, nper, pv, fv, t);
      const rawIpmt = fvCalc(rate, per - 1, pmt, pv, t) * rate;
      return finite(t === 1 ? rawIpmt / (1 + rate) : rawIpmt);
    },
  },
  {
    name: 'PPMT',
    category: 'financial',
    minArgs: 4,
    maxArgs: 6,
    signature: [['rate', 'per', 'nper', 'pv', '[fv]', '[type]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 4 || args.length > 6) return error('#VALUE!');
      const rate = numOrDefault(args[0], 0, ctx);
      const per = numOrDefault(args[1], 0, ctx);
      const nper = numOrDefault(args[2], 0, ctx);
      const pv = numOrDefault(args[3], 0, ctx);
      const fv = numOrDefault(args[4], 0, ctx);
      const type = numOrDefault(args[5], 0, ctx);
      if (isError(rate)) return rate;
      if (isError(per)) return per;
      if (isError(nper)) return nper;
      if (isError(pv)) return pv;
      if (isError(fv)) return fv;
      if (isError(type)) return type;
      const t = type !== 0 ? 1 : 0;
      if (per < 1 || per > nper || nper <= 0 || rate <= -1) return error('#NUM!');
      const pmt = pmtCalc(rate, nper, pv, fv, t);
      if (rate === 0 || (t === 1 && per === 1)) return finite(pmt);
      const rawIpmt = fvCalc(rate, per - 1, pmt, pv, t) * rate;
      const ipmt = t === 1 ? rawIpmt / (1 + rate) : rawIpmt;
      return finite(pmt - ipmt);
    },
  },
  {
    name: 'SLN',
    category: 'financial',
    minArgs: 3,
    maxArgs: 3,
    signature: [['cost', 'salvage', 'life']],
    evaluate(args, ctx): Scalar {
      const values = evaluateScalarArgs(args, ctx);
      if (!Array.isArray(values)) return values;
      if (values.length !== 3) return error('#VALUE!');
      const cost = ctx.number(values[0]!);
      const salvage = ctx.number(values[1]!);
      const life = ctx.number(values[2]!);
      if (Number.isNaN(cost) || Number.isNaN(salvage) || Number.isNaN(life)) return error('#VALUE!');
      if (life === 0) return error('#DIV/0!');
      return finite((cost - salvage) / life);
    },
  },
  {
    name: 'DB',
    category: 'financial',
    minArgs: 4,
    maxArgs: 5,
    signature: [['cost', 'salvage', 'life', 'period', '[month]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 4 || args.length > 5) return error('#VALUE!');
      const cost = numOrDefault(args[0], 0, ctx);
      const salvage = numOrDefault(args[1], 0, ctx);
      const life = numOrDefault(args[2], 0, ctx);
      const period = numOrDefault(args[3], 0, ctx);
      const month = numOrDefault(args[4], 12, ctx);
      if (isError(cost)) return cost;
      if (isError(salvage)) return salvage;
      if (isError(life)) return life;
      if (isError(period)) return period;
      if (isError(month)) return month;
      const m = Math.trunc(month);
      const p = Math.trunc(period);
      const l = Math.trunc(life);
      if (cost < 0 || salvage < 0 || l < 1 || m < 1 || m > 12 || p < 1 || p > (m === 12 ? l : l + 1)) {
        return error('#NUM!');
      }
      if (cost === 0) return 0;
      const rate = Math.round((1 - (salvage / cost) ** (1 / l)) * 1000) / 1000;
      let totalDepr = 0;
      let currentDepr = 0;
      for (let i = 1; i <= p; i++) {
        if (i === 1) currentDepr = cost * rate * (m / 12);
        else if (i === l + 1) currentDepr = (cost - totalDepr) * rate * ((12 - m) / 12);
        else currentDepr = (cost - totalDepr) * rate;
        totalDepr += currentDepr;
      }
      return finite(currentDepr);
    },
  },
  {
    name: 'DDB',
    category: 'financial',
    minArgs: 4,
    maxArgs: 5,
    signature: [['cost', 'salvage', 'life', 'period', '[factor]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 4 || args.length > 5) return error('#VALUE!');
      const cost = numOrDefault(args[0], 0, ctx);
      const salvage = numOrDefault(args[1], 0, ctx);
      const life = numOrDefault(args[2], 0, ctx);
      const period = numOrDefault(args[3], 0, ctx);
      const factor = numOrDefault(args[4], 2, ctx);
      if (isError(cost)) return cost;
      if (isError(salvage)) return salvage;
      if (isError(life)) return life;
      if (isError(period)) return period;
      if (isError(factor)) return factor;
      if (cost < 0 || salvage < 0 || life <= 0 || period < 1 || period > life || factor <= 0) {
        return error('#NUM!');
      }
      if (cost <= salvage) return 0;
      let book = cost;
      let depr = 0;
      const wholePeriods = Math.floor(period);
      const frac = period - wholePeriods;
      for (let i = 1; i <= wholePeriods; i++) {
        depr = Math.min((book * factor) / life, Math.max(0, book - salvage));
        book -= depr;
      }
      if (frac > 0) {
        depr = Math.min((book * factor * frac) / life, Math.max(0, book - salvage));
      }
      return finite(depr);
    },
  },
  {
    name: 'SYD',
    category: 'financial',
    minArgs: 4,
    maxArgs: 4,
    signature: [['cost', 'salvage', 'life', 'per']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 4) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined]);
      if (isError(a)) return a;
      const cost = a[0]!, salvage = a[1]!, life = a[2]!, per = a[3]!;
      if (salvage < 0 || life <= 0 || per <= 0 || per > life) return error('#NUM!');
      return finite(((cost - salvage) * (life - per + 1) * 2) / (life * (life + 1)));
    },
  },
  {
    name: 'VDB',
    category: 'financial',
    minArgs: 5,
    maxArgs: 7,
    signature: [['cost', 'salvage', 'life', 'start_period', 'end_period', '[factor]', '[no_switch]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 5 || args.length > 7) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, 2, 0]);
      if (isError(a)) return a;
      const cost = a[0]!, salvage = a[1]!, life = a[2]!, start = a[3]!, end = a[4]!, factor = a[5]!, noSwitch = a[6]!;
      if (cost < 0 || salvage < 0 || life <= 0 || start < 0 || end < start || end > life || factor < 0) return error('#NUM!');
      return finite(vdb(cost, salvage, life, start, end, factor, noSwitch !== 0));
    },
  },
  {
    name: 'AMORDEGRC',
    category: 'financial',
    minArgs: 6,
    maxArgs: 7,
    signature: [['cost', 'date_purchased', 'first_period', 'salvage', 'period', 'rate', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 6 || args.length > 7) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const purchased = validDateSerial(a[1]!);
      const first = validDateSerial(a[2]!);
      const cost = a[0]!, salvage = a[3]!, period = a[4]!, rate = a[5]!, basis = Math.floor(a[6]!);
      if (purchased === null || first === null || badAmortizationBasis(basis) || cost < 0 || salvage < 0 || salvage > cost || period < 0 || purchased > first || rate <= 0) {
        return error('#NUM!');
      }
      const r = rate * amortizationCoefficient(1 / rate);
      if (!Number.isFinite(r)) return error('#NUM!');
      const last = Math.floor(1 / rate);
      let dep = Math.min(roundToInteger(firstAmortizationPeriod(purchased, first, basis) * r * cost), cost - salvage);
      let book = cost - dep;
      let rest = book - salvage;
      const n = Math.trunc(period);
      if (n > last) return 0;
      for (let k = 0; k < n; k++) {
        if (dep === 0 && k > 0 && k + 2 < last) k = Math.min(n, last - 2) - 1;
        if (k + 1 === last) {
          book = 0;
          continue;
        }
        dep = roundToInteger(k + 2 === last ? book * 0.5 : r * book);
        rest -= dep;
        if (rest < 0) return n - k <= 1 ? dep : 0;
        book -= dep;
      }
      return finite(dep);
    },
  },
  {
    name: 'AMORLINC',
    category: 'financial',
    minArgs: 6,
    maxArgs: 7,
    signature: [['cost', 'date_purchased', 'first_period', 'salvage', 'period', 'rate', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 6 || args.length > 7) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const purchased = validDateSerial(a[1]!);
      const first = validDateSerial(a[2]!);
      const cost = a[0]!, salvage = a[3]!, period = a[4]!, rate = a[5]!, basis = Math.floor(a[6]!);
      if (purchased === null || first === null || badAmortizationBasis(basis) || cost < 0 || salvage < 0 || salvage > cost || period < 0 || purchased > first || rate <= 0) {
        return error('#NUM!');
      }
      const full = cost * rate;
      const initial = Math.min(firstAmortizationPeriod(purchased, first, basis) * full, cost - salvage);
      const n = Math.trunc(period);
      if (n === 0) return finite(initial);
      if (full === 0) return 0;
      const whole = Math.floor((cost - salvage - initial) / full);
      if (n <= whole) return finite(full);
      if (n === whole + 1) return finite(cost - salvage - full * whole - initial);
      return 0;
    },
  },
  {
    name: 'MIRR',
    category: 'financial',
    minArgs: 3,
    maxArgs: 3,
    signature: [['values', 'finance_rate', 'reinvest_rate']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 3) return error('#VALUE!');
      const flows = collectSeries(args[0]!, ctx);
      if (isError(flows)) return flows;
      const a = numberArgs(args.slice(1), ctx, [undefined, undefined]);
      if (isError(a)) return a;
      const finance = a[0]!, reinvest = a[1]!;
      const n = flows.length;
      if (finance === -1 || reinvest === -1 || n < 2) return error('#DIV/0!');
      let positive = 0;
      let negative = 0;
      for (let i = 0; i < n; i++) {
        if (flows[i]! > 0) positive += flows[i]! * (1 + reinvest) ** (n - 1 - i);
        else negative += flows[i]! / (1 + finance) ** i;
      }
      if (positive === 0 || negative === 0) return error('#DIV/0!');
      return finite((-positive / negative) ** (1 / (n - 1)) - 1);
    },
  },
  {
    name: 'FVSCHEDULE',
    category: 'financial',
    minArgs: 2,
    maxArgs: 2,
    signature: [['principal', 'schedule']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 2) return error('#VALUE!');
      const a = numberArgs([args[0]!], ctx, [undefined]);
      if (isError(a)) return a;
      const rates = collectSchedule(args[1]!, ctx);
      if (isError(rates)) return rates;
      let value = a[0]!;
      for (const rate of rates) value *= 1 + rate;
      return finite(value);
    },
  },
  {
    name: 'PDURATION',
    category: 'financial',
    minArgs: 3,
    maxArgs: 3,
    signature: [['rate', 'pv', 'fv']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 3) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined]);
      if (isError(a)) return a;
      const rate = a[0]!, pv = a[1]!, fv = a[2]!;
      if (rate <= 0 || pv <= 0 || fv <= 0) return error('#NUM!');
      return finite((Math.log(fv) - Math.log(pv)) / Math.log(1 + rate));
    },
  },
  {
    name: 'RRI',
    category: 'financial',
    minArgs: 3,
    maxArgs: 3,
    signature: [['nper', 'pv', 'fv']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 3) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined]);
      if (isError(a)) return a;
      const nper = a[0]!, pv = a[1]!, fv = a[2]!;
      if (nper <= 0 || pv <= 0 || fv < 0) return error('#NUM!');
      return finite((fv / pv) ** (1 / nper) - 1);
    },
  },
  {
    name: 'ISPMT',
    category: 'financial',
    minArgs: 4,
    maxArgs: 4,
    signature: [['rate', 'per', 'nper', 'pv']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 4) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined]);
      if (isError(a)) return a;
      const rate = a[0]!, per = a[1]!, nper = a[2]!, pv = a[3]!;
      if (nper === 0) return error('#DIV/0!');
      return finite(pv * rate * (per / nper - 1));
    },
  },
  {
    name: 'CUMIPMT',
    category: 'financial',
    minArgs: 6,
    maxArgs: 6,
    signature: [['rate', 'nper', 'pv', 'start_period', 'end_period', 'type']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 6) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, undefined]);
      if (isError(a)) return a;
      return cumulativePayment(a[0]!, a[1]!, a[2]!, a[3]!, a[4]!, a[5]!, false);
    },
  },
  {
    name: 'CUMPRINC',
    category: 'financial',
    minArgs: 6,
    maxArgs: 6,
    signature: [['rate', 'nper', 'pv', 'start_period', 'end_period', 'type']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 6) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, undefined]);
      if (isError(a)) return a;
      return cumulativePayment(a[0]!, a[1]!, a[2]!, a[3]!, a[4]!, a[5]!, true);
    },
  },
  {
    name: 'EFFECT',
    category: 'financial',
    minArgs: 2,
    maxArgs: 2,
    signature: [['nominal_rate', 'npery']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 2) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined]);
      if (isError(a)) return a;
      const rate = a[0]!, periods = Math.trunc(a[1]!);
      if (rate <= 0 || periods < 1) return error('#NUM!');
      return finite((1 + rate / periods) ** periods - 1);
    },
  },
  {
    name: 'NOMINAL',
    category: 'financial',
    minArgs: 2,
    maxArgs: 2,
    signature: [['effect_rate', 'npery']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 2) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined]);
      if (isError(a)) return a;
      const rate = a[0]!, periods = Math.trunc(a[1]!);
      if (rate <= 0 || periods < 1) return error('#NUM!');
      return finite(((1 + rate) ** (1 / periods) - 1) * periods);
    },
  },
  {
    name: 'DOLLARDE',
    category: 'financial',
    minArgs: 2,
    maxArgs: 2,
    signature: [['fractional_dollar', 'fraction']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 2) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined]);
      if (isError(a)) return a;
      const x = a[0]!, fraction = Math.floor(a[1]!);
      if (fraction < 0) return error('#NUM!');
      if (fraction < 1) return error('#DIV/0!');
      const whole = Math.trunc(x);
      return finite(whole + ((x - whole) * powerOfTen(fraction)) / fraction);
    },
  },
  {
    name: 'DOLLARFR',
    category: 'financial',
    minArgs: 2,
    maxArgs: 2,
    signature: [['decimal_dollar', 'fraction']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 2) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined]);
      if (isError(a)) return a;
      const x = a[0]!, fraction = Math.floor(a[1]!);
      if (fraction < 0) return error('#NUM!');
      if (fraction < 1) return error('#DIV/0!');
      const whole = Math.trunc(x);
      return finite(whole + ((x - whole) * fraction) / powerOfTen(fraction));
    },
  },
  {
    name: 'ACCRINT',
    category: 'financial',
    minArgs: 6,
    maxArgs: 8,
    signature: [['issue', 'first_interest', 'settlement', 'rate', 'par', 'frequency', '[basis]', '[calc_method]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 6 || args.length > 8) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, 1000, undefined, 0, 1], [4]);
      if (isError(a)) return a;
      const issue = validDateSerial(a[0]!, 1);
      const first = validDateSerial(a[1]!, 1);
      const settlement = validDateSerial(a[2]!);
      const rate = a[3]!, par = a[4]!, frequency = Math.floor(a[5]!), basis = Math.floor(a[6]!), calc = a[7]!;
      if (issue === null || first === null || settlement === null || !validFrequency(frequency) || rate <= 0 || par <= 0 || !validBasis(basis) || issue >= settlement) {
        return error('#NUM!');
      }
      const periods = accruedPeriods(issue, first, settlement, frequency, basis, calc !== 0);
      return finite(periods * ((par * rate) / frequency));
    },
  },
  {
    name: 'ACCRINTM',
    category: 'financial',
    minArgs: 3,
    maxArgs: 5,
    signature: [['issue', 'settlement', 'rate', '[par]', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 5) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, 1000, 0], [3]);
      if (isError(a)) return a;
      const issue = validDateSerial(a[0]!);
      const settlement = validDateSerial(a[1]!);
      const rate = a[2]!, par = a[3]!, basis = Math.floor(a[4]!);
      if (issue === null || settlement === null || issue >= settlement || !validBasis(basis) || rate <= 0 || par <= 0) return error('#NUM!');
      return finite(par * rate * yearFrac(issue, settlement, basis));
    },
  },
  {
    name: 'DISC',
    category: 'financial',
    minArgs: 4,
    maxArgs: 5,
    signature: [['settlement', 'maturity', 'pr', 'redemption', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 4 || args.length > 5) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      return discountSecurity(a[0]!, a[1]!, a[2]!, a[3]!, Math.floor(a[4]!), years => (a[3]! - a[2]!) / a[3]! / years);
    },
  },
  {
    name: 'DURATION',
    category: 'financial',
    minArgs: 5,
    maxArgs: 6,
    signature: [['settlement', 'maturity', 'coupon', 'yld', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 5 || args.length > 6) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, rate, yld, frequency, basis] = [a[0]!, a[1]!, a[2]!, a[3]!, Math.floor(a[4]!), Math.floor(a[5]!)];
      if (badCoupon(settlement, maturity, frequency, basis) || rate < 0 || yld < 0) return error('#NUM!');
      return finite(macaulayDuration(settlement, maturity, rate, yld, frequency, basis));
    },
  },
  {
    name: 'MDURATION',
    category: 'financial',
    minArgs: 5,
    maxArgs: 6,
    signature: [['settlement', 'maturity', 'coupon', 'yld', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 5 || args.length > 6) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, rate, yld, frequency, basis] = [a[0]!, a[1]!, a[2]!, a[3]!, Math.floor(a[4]!), Math.floor(a[5]!)];
      if (badCoupon(settlement, maturity, frequency, basis) || rate < 0 || yld < 0) return error('#NUM!');
      return finite(macaulayDuration(settlement, maturity, rate, yld, frequency, basis) / (1 + yld / frequency));
    },
  },
  {
    name: 'INTRATE',
    category: 'financial',
    minArgs: 4,
    maxArgs: 5,
    signature: [['settlement', 'maturity', 'investment', 'redemption', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 4 || args.length > 5) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      return discountSecurity(a[0]!, a[1]!, a[2]!, a[3]!, Math.floor(a[4]!), years => (a[3]! - a[2]!) / a[2]! / years);
    },
  },
  {
    name: 'PRICE',
    category: 'financial',
    minArgs: 6,
    maxArgs: 7,
    signature: [['settlement', 'maturity', 'rate', 'yld', 'redemption', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 6 || args.length > 7) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, rate, yld, redemption, frequency, basis] = [a[0]!, a[1]!, a[2]!, a[3]!, a[4]!, Math.floor(a[5]!), Math.floor(a[6]!)];
      if (badCoupon(settlement, maturity, frequency, basis) || rate < 0 || yld < 0 || redemption <= 0) return error('#NUM!');
      if (coupons(settlement, maturity, frequency).early) return error('#NUM!');
      return finite(bondPrice(bondSchedule(settlement, maturity, frequency, basis), rate, yld, redemption, frequency));
    },
  },
  {
    name: 'PRICEDISC',
    category: 'financial',
    minArgs: 4,
    maxArgs: 5,
    signature: [['settlement', 'maturity', 'discount', 'redemption', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 4 || args.length > 5) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      return discountSecurity(a[0]!, a[1]!, a[2]!, a[3]!, Math.floor(a[4]!), years => a[3]! - a[2]! * a[3]! * years);
    },
  },
  {
    name: 'PRICEMAT',
    category: 'financial',
    minArgs: 5,
    maxArgs: 6,
    signature: [['settlement', 'maturity', 'issue', 'rate', 'yld', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 5 || args.length > 6) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const settlement = validDateSerial(a[0]!);
      const maturity = validDateSerial(a[1]!);
      const issue = validDateSerial(a[2]!);
      const rate = a[3]!, yld = a[4]!, basis = Math.floor(a[5]!);
      if (settlement === null || maturity === null || issue === null || settlement >= maturity || issue > settlement || !validBasis(basis) || rate < 0 || yld < 0) return error('#NUM!');
      const { dim, a: accrued, dsm } = atMaturityTerms(settlement, maturity, issue, basis);
      return finite(((1 + dim * rate) / (1 + dsm * yld) - accrued * rate) * 100);
    },
  },
  {
    name: 'ODDFPRICE',
    category: 'financial',
    minArgs: 8,
    maxArgs: 9,
    signature: [['settlement', 'maturity', 'issue', 'first_coupon', 'rate', 'yld', 'redemption', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 8 || args.length > 9) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, issue, first, rate, yld, redemption, frequency, basis] =
        [a[0]!, a[1]!, a[2]!, a[3]!, a[4]!, a[5]!, a[6]!, Math.floor(a[7]!), Math.floor(a[8]!)];
      if (oddFirstInvalid(settlement, maturity, issue, first, frequency, basis) || rate < 0 || yld < 0 || redemption <= 0) {
        return error('#NUM!');
      }
      return finite(oddFirstPrice(oddFirstTerms(settlement, maturity, issue, first, frequency, basis), rate, yld, redemption, frequency));
    },
  },
  {
    name: 'ODDFYIELD',
    category: 'financial',
    minArgs: 8,
    maxArgs: 9,
    signature: [['settlement', 'maturity', 'issue', 'first_coupon', 'rate', 'pr', 'redemption', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 8 || args.length > 9) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, issue, first, rate, price, redemption, frequency, basis] =
        [a[0]!, a[1]!, a[2]!, a[3]!, a[4]!, a[5]!, a[6]!, Math.floor(a[7]!), Math.floor(a[8]!)];
      if (oddFirstInvalid(settlement, maturity, issue, first, frequency, basis) || rate < 0 || price <= 0 || redemption <= 0) {
        return error('#NUM!');
      }
      const terms = oddFirstTerms(settlement, maturity, issue, first, frequency, basis);
      const solved = solveDecreasing(y => oddFirstPrice(terms, rate, y, redemption, frequency) - price, rate || 0.05, -frequency + 1e-9);
      return solved === null ? error('#NUM!') : finite(solved);
    },
  },
  {
    name: 'ODDLPRICE',
    category: 'financial',
    minArgs: 7,
    maxArgs: 8,
    signature: [['settlement', 'maturity', 'last_interest', 'rate', 'yld', 'redemption', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 7 || args.length > 8) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, last, rate, yld, redemption, frequency, basis] =
        [a[0]!, a[1]!, a[2]!, a[3]!, a[4]!, a[5]!, Math.floor(a[6]!), Math.floor(a[7]!)];
      if (oddLastInvalid(settlement, maturity, last, frequency, basis) || rate < 0 || yld < 0 || redemption <= 0) return error('#NUM!');
      const { dc, a: accrued, dsc } = oddLastTerms(settlement, maturity, last, frequency, basis);
      const coupon = (100 * rate) / frequency;
      return finite((redemption + dc * coupon) / (1 + (dsc * yld) / frequency) - accrued * coupon);
    },
  },
  {
    name: 'ODDLYIELD',
    category: 'financial',
    minArgs: 7,
    maxArgs: 8,
    signature: [['settlement', 'maturity', 'last_interest', 'rate', 'pr', 'redemption', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 7 || args.length > 8) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, last, rate, price, redemption, frequency, basis] =
        [a[0]!, a[1]!, a[2]!, a[3]!, a[4]!, a[5]!, Math.floor(a[6]!), Math.floor(a[7]!)];
      if (oddLastInvalid(settlement, maturity, last, frequency, basis) || rate < 0 || price <= 0 || redemption <= 0) return error('#NUM!');
      const { dc, a: accrued, dsc } = oddLastTerms(settlement, maturity, last, frequency, basis);
      const coupon = (100 * rate) / frequency;
      const paid = price + accrued * coupon;
      return finite(((redemption + dc * coupon - paid) / paid) * (frequency / dsc));
    },
  },
  {
    name: 'RECEIVED',
    category: 'financial',
    minArgs: 4,
    maxArgs: 5,
    signature: [['settlement', 'maturity', 'investment', 'discount', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 4 || args.length > 5) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      return discountSecurity(a[0]!, a[1]!, a[2]!, a[3]!, Math.floor(a[4]!), years => {
        const d = 1 - a[3]! * years;
        return d <= 0 ? NaN : a[2]! / d;
      });
    },
  },
  {
    name: 'TBILLEQ',
    category: 'financial',
    minArgs: 3,
    maxArgs: 3,
    signature: [['settlement', 'maturity', 'discount']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 3) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined]);
      if (isError(a)) return a;
      const discount = a[2]!;
      const dsm = tbillDays(a[0]!, a[1]!, discount);
      if (isError(dsm)) return dsm;
      const price = 100 * (1 - (discount * dsm) / 360);
      if (price <= 0) return error('#NUM!');
      if (dsm <= 182) return finite((365 * discount) / (360 - discount * dsm));
      const t = Math.min(dsm / 365, 1);
      return finite((-2 * t + 2 * Math.sqrt(t * t - (2 * t - 1) * (1 - 100 / price))) / (2 * t - 1));
    },
  },
  {
    name: 'TBILLPRICE',
    category: 'financial',
    minArgs: 3,
    maxArgs: 3,
    signature: [['settlement', 'maturity', 'discount']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 3) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined]);
      if (isError(a)) return a;
      const dsm = tbillDays(a[0]!, a[1]!, a[2]!);
      if (isError(dsm)) return dsm;
      const price = 100 * (1 - (a[2]! * dsm) / 360);
      return price <= 0 ? error('#NUM!') : finite(price);
    },
  },
  {
    name: 'TBILLYIELD',
    category: 'financial',
    minArgs: 3,
    maxArgs: 3,
    signature: [['settlement', 'maturity', 'pr']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 3) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined]);
      if (isError(a)) return a;
      const dsm = tbillDays(a[0]!, a[1]!, a[2]!);
      if (isError(dsm)) return dsm;
      return finite(((100 - a[2]!) / a[2]!) * (360 / dsm));
    },
  },
  {
    name: 'YIELD',
    category: 'financial',
    minArgs: 6,
    maxArgs: 7,
    signature: [['settlement', 'maturity', 'rate', 'pr', 'redemption', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 6 || args.length > 7) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, rate, price, redemption, frequency, basis] = [a[0]!, a[1]!, a[2]!, a[3]!, a[4]!, Math.floor(a[5]!), Math.floor(a[6]!)];
      if (badCoupon(settlement, maturity, frequency, basis) || rate < 0 || price <= 0 || redemption <= 0) return error('#NUM!');
      if (coupons(settlement, maturity, frequency).early) return error('#NUM!');
      const s = bondSchedule(settlement, maturity, frequency, basis);
      if (s.n === 1) {
        const paid = price / 100 + ((s.a / s.e) * rate) / frequency;
        return finite(((redemption / 100 + rate / frequency - paid) / paid) * ((frequency * s.e) / s.dsc));
      }
      const solved = solveDecreasing(y => bondPrice(s, rate, y, redemption, frequency) - price, rate || 0.05, -frequency + 1e-9);
      return solved === null ? error('#NUM!') : finite(solved);
    },
  },
  {
    name: 'YIELDDISC',
    category: 'financial',
    minArgs: 4,
    maxArgs: 5,
    signature: [['settlement', 'maturity', 'pr', 'redemption', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 4 || args.length > 5) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      return discountSecurity(a[0]!, a[1]!, a[2]!, a[3]!, Math.floor(a[4]!), years => (a[3]! - a[2]!) / a[2]! / years);
    },
  },
  {
    name: 'YIELDMAT',
    category: 'financial',
    minArgs: 5,
    maxArgs: 6,
    signature: [['settlement', 'maturity', 'issue', 'rate', 'pr', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 5 || args.length > 6) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const settlement = validDateSerial(a[0]!);
      const maturity = validDateSerial(a[1]!);
      const issue = validDateSerial(a[2]!);
      const rate = a[3]!, price = a[4]!, basis = Math.floor(a[5]!);
      if (settlement === null || maturity === null || issue === null || settlement >= maturity || issue > settlement || !validBasis(basis) || rate < 0 || price <= 0) return error('#NUM!');
      const { dim, a: accrued, dsm } = atMaturityTerms(settlement, maturity, issue, basis);
      return finite(((1 + dim * rate) / (price / 100 + accrued * rate) - 1) / dsm);
    },
  },
  {
    name: 'COUPDAYBS',
    category: 'financial',
    minArgs: 3,
    maxArgs: 4,
    signature: [['settlement', 'maturity', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 4) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, frequency, basis] = [a[0]!, a[1]!, Math.floor(a[2]!), Math.floor(a[3]!)];
      if (badCoupon(settlement, maturity, frequency, basis)) return error('#NUM!');
      return finite(couponDays(coupons(settlement, maturity, frequency), basis, frequency).a);
    },
  },
  {
    name: 'COUPDAYS',
    category: 'financial',
    minArgs: 3,
    maxArgs: 4,
    signature: [['settlement', 'maturity', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 4) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, frequency, basis] = [a[0]!, a[1]!, Math.floor(a[2]!), Math.floor(a[3]!)];
      if (badCoupon(settlement, maturity, frequency, basis)) return error('#NUM!');
      const c = coupons(settlement, maturity, frequency);
      return finite(basis === 1 ? actualCouponDays(c, ymd(maturity), frequency) : normalDays(basis, frequency));
    },
  },
  {
    name: 'COUPDAYSNC',
    category: 'financial',
    minArgs: 3,
    maxArgs: 4,
    signature: [['settlement', 'maturity', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 4) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, frequency, basis] = [a[0]!, a[1]!, Math.floor(a[2]!), Math.floor(a[3]!)];
      if (badCoupon(settlement, maturity, frequency, basis)) return error('#NUM!');
      return finite(couponDays(coupons(settlement, maturity, frequency), basis, frequency).dsc);
    },
  },
  {
    name: 'COUPNCD',
    category: 'financial',
    minArgs: 3,
    maxArgs: 4,
    signature: [['settlement', 'maturity', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 4) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, frequency, basis] = [a[0]!, a[1]!, Math.floor(a[2]!), Math.floor(a[3]!)];
      if (badCoupon(settlement, maturity, frequency, basis)) return error('#NUM!');
      return finite(serialOfYmd(coupons(settlement, maturity, frequency).ncd));
    },
  },
  {
    name: 'COUPNUM',
    category: 'financial',
    minArgs: 3,
    maxArgs: 4,
    signature: [['settlement', 'maturity', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 4) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, frequency, basis] = [a[0]!, a[1]!, Math.floor(a[2]!), Math.floor(a[3]!)];
      if (badCoupon(settlement, maturity, frequency, basis)) return error('#NUM!');
      const n = coupons(settlement, maturity, frequency).n;
      return n || error('#NUM!');
    },
  },
  {
    name: 'COUPPCD',
    category: 'financial',
    minArgs: 3,
    maxArgs: 4,
    signature: [['settlement', 'maturity', 'frequency', '[basis]']],
    evaluate(args, ctx): Scalar {
      if (args.length < 3 || args.length > 4) return error('#VALUE!');
      const a = numberArgs(args, ctx, [undefined, undefined, undefined, 0]);
      if (isError(a)) return a;
      const [settlement, maturity, frequency, basis] = [a[0]!, a[1]!, Math.floor(a[2]!), Math.floor(a[3]!)];
      if (badCoupon(settlement, maturity, frequency, basis)) return error('#NUM!');
      return finite(serialOfYmd(coupons(settlement, maturity, frequency).pcd));
    },
  },
];
