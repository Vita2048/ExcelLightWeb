import { excelDateParts } from '../../core/date-serial-probe';

export interface Ymd {
  readonly y: number;
  readonly m: number;
  readonly d: number;
}

const dayMs = 86_400_000;
const epoch = Date.UTC(1899, 11, 31);
export const maxDateSerial = 2_958_465;

export function validDateSerial(raw: number, min = 0): number | null {
  const day = Math.trunc(raw);
  return day < min || day > maxDateSerial ? null : day;
}

export function daysInMonth(year: number, month: number): number {
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

export function isLeapYear(year: number): boolean {
  return year % 400 === 0 || (year % 4 === 0 && year % 100 !== 0);
}

export function serialOfYmd(x: Ymd): number {
  if (x.y === 1900 && x.m === 2 && x.d === 29) return 60;
  let serial = Math.round((Date.UTC(x.y, x.m - 1, x.d) - epoch) / dayMs);
  if (x.y > 1900 || (x.y === 1900 && x.m > 2)) serial += 1;
  return serial;
}

export function ymd(serial: number): Ymd {
  const day = Math.trunc(serial);
  if (day === 0) return { y: 1900, m: 1, d: 0 };
  const [y, m, d] = excelDateParts(day);
  return { y, m, d };
}

export function utcDays(y: number, m: number, d: number): number {
  return Date.UTC(y, m - 1, d) / dayMs;
}

export function addMonths(y: number, m: number, months: number): { y: number; m: number } {
  const total = y * 12 + (m - 1) + months;
  return { y: Math.floor(total / 12), m: (total % 12 + 12) % 12 + 1 };
}

export function cmp(a: Ymd, b: Ymd): number {
  return a.y - b.y || a.m - b.m || a.d - b.d;
}

const lastOfFeb = (x: Ymd) => x.m === 2 && x.d === (isLeapYear(x.y) ? 29 : 28);

function d360(a: Ymd, b: Ymd, d1: number, d2: number): number {
  return (b.y - a.y) * 360 + (b.m - a.m) * 30 + (d2 - d1);
}

/** European 30/360: both days capped at 30. */
export function euro360(a: Ymd, b: Ymd): number {
  return d360(a, b, Math.min(a.d, 30), Math.min(b.d, 30));
}

/** The ToolPak's 30/360 for YEARFRAC basis 0 and the coupon functions. */
export function days30(a: Ymd, b: Ymd): number {
  let d1 = a.d;
  let d2 = b.d;
  if (d1 === 31 && d2 === 31) [d1, d2] = [30, 30];
  else if (d1 === 31) d1 = 30;
  else if (d1 === 30 && d2 === 31) d2 = 30;
  else if (lastOfFeb(a) && lastOfFeb(b)) [d1, d2] = [30, 30];
  else if (lastOfFeb(a)) d1 = 30;
  return d360(a, b, d1, d2);
}

/** ACCRINT's 30/360: a last-of-February start is the 30th, the end's 31st moves when `both` or the start is the 30th. */
export function us360(a: Ymd, b: Ymd, both: boolean): number {
  let d1 = a.d;
  let d2 = b.d;
  if (lastOfFeb(b) && (lastOfFeb(a) || both)) d2 = 30;
  if (d2 === 31 && (d1 >= 30 || both)) d2 = 30;
  if (d1 === 31 || lastOfFeb(a)) d1 = 30;
  return d360(a, b, d1, d2);
}

/** The year length of an actual/actual span: 365 or 366 within a year, else the real calendar's average. */
export function yearLength(start: number, end: number): number {
  const a = ymd(start);
  const b = ymd(end);
  if (a.y === b.y || (b.y === a.y + 1 && (a.m > b.m || (a.m === b.m && a.d >= b.d)))) {
    const mar1a = serialOfYmd({ y: a.y, m: 3, d: 1 });
    const mar1b = serialOfYmd({ y: b.y, m: 3, d: 1 });
    const leap = a.y === b.y
      ? isLeapYear(a.y)
      : (isLeapYear(a.y) && start < mar1a && end >= mar1a) ||
        (isLeapYear(b.y) && end >= mar1b && start < mar1b);
    return leap || (b.m === 2 && b.d === 29) ? 366 : 365;
  }
  return (utcDays(b.y + 1, 1, 1) - utcDays(a.y, 1, 1)) / (b.y - a.y + 1);
}

export function yearFrac(start: number, end: number, basis: number): number {
  start = Math.trunc(start);
  end = Math.trunc(end);
  if (start > end) [start, end] = [end, start];
  if (basis === 0) return days30(ymd(start), ymd(end)) / 360;
  if (basis === 1) return (end - start) / yearLength(start, end);
  if (basis === 2) return (end - start) / 360;
  if (basis === 3) return (end - start) / 365;
  return euro360(ymd(start), ymd(end)) / 360;
}

export const validBasis = (basis: number) => basis >= 0 && basis <= 4;

export const validFrequency = (frequency: number) => frequency === 1 || frequency === 2 || frequency === 4;

/** The coupon period in days on the 30/360 and actual/360, actual/365 bases. */
export const normalDays = (basis: number, frequency: number) => (basis === 3 ? 365 : 360) / frequency;

/** A coupon date `periods` from `anchor`; a month-end anchor keeps month ends. */
export function couponDate(anchor: Ymd, periods: number, frequency: number, eom = true): Ymd {
  const t = addMonths(anchor.y, anchor.m, (periods * 12) / frequency);
  const last = daysInMonth(t.y, t.m);
  const d = eom && anchor.d === daysInMonth(anchor.y, anchor.m) ? last : Math.min(anchor.d, last);
  return { y: t.y, m: t.m, d };
}

/** The k with date(k) ≤ x < date(k + 1) on the coupon schedule anchored at `anchor`. */
export function periodOf(anchor: Ymd, x: Ymd, frequency: number): number {
  let k = Math.floor((((x.y - anchor.y) * 12 + (x.m - anchor.m)) * frequency) / 12);
  while (cmp(couponDate(anchor, k, frequency), x) > 0) k--;
  while (cmp(couponDate(anchor, k + 1, frequency), x) <= 0) k++;
  return k;
}

export function daysBetween(a: Ymd, b: Ymd, basis: number): number {
  if (basis === 0) return cmp(a, b) <= 0 ? days30(a, b) : -days30(b, a);
  if (basis === 4) return euro360(a, b);
  return serialOfYmd(b) - serialOfYmd(a);
}

export interface Coupons {
  readonly settlement: number;
  readonly settle: Ymd;
  readonly pcd: Ymd;
  readonly early: boolean;
  readonly ncd: Ymd;
  /** Coupons from settlement to maturity; 0 when the previous coupon date is before 1900. */
  readonly n: number;
}

export function coupons(settlement: number, maturity: number, frequency: number): Coupons {
  settlement = Math.trunc(settlement);
  maturity = Math.trunc(maturity);
  const settle = ymd(settlement);
  const mat = ymd(maturity);
  const k = periodOf(mat, settle, frequency);
  const pcd = couponDate(mat, k, frequency);
  const ncd = couponDate(mat, k + 1, frequency);
  if (serialOfYmd(pcd) < 0) return { settlement, settle, pcd: ymd(0), early: true, ncd, n: 0 };
  return { settlement, settle, pcd, early: false, ncd, n: -k };
}

export const badCoupon = (settlement: number, maturity: number, frequency: number, basis: number) =>
  validDateSerial(settlement) === null || validDateSerial(maturity) === null ||
  Math.trunc(settlement) >= Math.trunc(maturity) || !validFrequency(frequency) || !validBasis(basis);

const daysFrom = (c: Coupons, basis: number) =>
  basis === 0 || basis === 4 ? daysBetween(c.pcd, c.settle, basis) : c.settlement - serialOfYmd(c.pcd);

const plain360 = (a: Ymd, b: Ymd) => d360(a, b, a.d, b.d);

/** A and DSC as COUPDAYBS and COUPDAYSNC answer them. */
export function couponDays(c: Coupons, basis: number, frequency: number) {
  const a = daysFrom(c, basis);
  const dsc = basis === 0
    ? c.early ? plain360(c.settle, c.ncd) : normalDays(0, frequency) - a
    : basis === 4 ? daysBetween(c.settle, c.ncd, 4) : serialOfYmd(c.ncd) - c.settlement;
  return { a, dsc };
}

/** E, A and DSC as PRICE, YIELD and DURATION take them: E on basis 1 is the actual period. */
/** E, A and DSC as PRICE, YIELD and DURATION take them: E on basis 1 is the actual period, and Excel defines DSC = E - A. */
export function bondDays(c: Coupons, basis: number, frequency: number) {
  const e = basis === 1 ? serialOfYmd(c.ncd) - serialOfYmd(c.pcd) : normalDays(basis, frequency);
  const a = daysFrom(c, basis);
  return { e, a, dsc: e - a };
}

/** The day of the month `steps` periods before maturity, each date stepped from the one before it. */
function steppedDay(mat: Ymd, steps: number, frequency: number): number {
  let { y, m, d } = mat;
  for (let i = 0; i < steps && d > 28; i++) {
    ({ y, m } = addMonths(y, m, -12 / frequency));
    d = Math.min(d, daysInMonth(y, m));
  }
  return d;
}

const daysTo = (a: Ymd, b: Ymd) => a.y < 1900
  ? utcDays(b.y, b.m, b.d) - utcDays(a.y, a.m, a.d)
  : serialOfYmd(b) - serialOfYmd(a);

/** COUPDAYS on basis 1: Excel steps the schedule back from maturity, keeping cut month days, then one period before settlement. */
export function actualCouponDays(c: Coupons, mat: Ymd, frequency: number): number {
  const steps = (((mat.y - c.ncd.y) * 12 + mat.m - c.ncd.m) * frequency) / 12;
  const at: Ymd = { ...c.ncd, d: steppedDay(mat, steps, frequency) };
  let next = cmp(at, c.settle) > 0 ? at : { ...couponDate(c.ncd, 1, frequency), d: steppedDay(mat, steps - 1, frequency) };
  const back = (x: Ymd) => couponDate(x, -1, frequency, x.d === daysInMonth(x.y, x.m));
  let from = back(next);
  while (cmp(from, c.settle) > 0) {
    next = from;
    from = back(next);
  }
  return daysTo(from, next);
}
