/**
 * Pure calendar-step timeline preparation, slot-to-serial mapping, and
 * detrended seasonality detection for `FORECAST.ETS*` functions.
 *
 * Zero React/DOM imports (compiled under `tsconfig.model.json`).
 */
import { excelDateParts } from '../core/date-serial-probe';
import { dateToSerial } from './formula-dates';
import { error, type FormulaError } from './formula-values';

export type ForecastTimeline =
  | {
      readonly kind: 'numeric';
      readonly origin: number;
      readonly step: number;
      readonly count: number;
    }
  | {
      readonly kind: 'calendar';
      readonly origin: number;
      readonly step: number;
      readonly count: number;
      readonly monthStep: number;
      readonly originYear: number;
      readonly originMonth: number;
      readonly originDay: number;
      readonly eom: boolean;
      readonly timeOfDay: number;
      readonly dateSystem: '1900' | '1904';
    };

export interface PreparedForecastSeries {
  readonly y: number[];
  readonly timeline: ForecastTimeline;
}

export interface TimelineEntry {
  readonly time: number;
  readonly value: number | null;
  readonly nonEmpty: boolean;
}

function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

function daysInMonth(year: number, month: number): number {
  if (month === 2) return isLeapYear(year) ? 29 : 28;
  if (month === 4 || month === 6 || month === 9 || month === 11) return 30;
  return 31;
}

function gcd(a: number, b: number): number {
  let x = Math.abs(Math.trunc(a));
  let y = Math.abs(Math.trunc(b));
  while (y !== 0) {
    const t = x % y;
    x = y;
    y = t;
  }
  return x;
}

function addCalendarMonthsSerial(
  year: number,
  month: number,
  day: number,
  eom: boolean,
  deltaMonths: number,
  dateSystem: '1900' | '1904',
): number {
  const zeroBased = (year * 12 + (month - 1)) + deltaMonths;
  const targetYear = Math.floor(zeroBased / 12);
  const targetMonth = (zeroBased - targetYear * 12) + 1;
  const maxDay = daysInMonth(targetYear, targetMonth);
  const targetDay = eom ? maxDay : Math.min(day, maxDay);
  return dateToSerial(targetYear, targetMonth, targetDay, dateSystem);
}

export function timelineSlotSerial(timeline: ForecastTimeline, slot: number): number {
  if (timeline.kind === 'numeric') {
    return timeline.origin + slot * timeline.step;
  }
  return (
    addCalendarMonthsSerial(
      timeline.originYear,
      timeline.originMonth,
      timeline.originDay,
      timeline.eom,
      slot * timeline.monthStep,
      timeline.dateSystem,
    ) + timeline.timeOfDay
  );
}

export function timelineTargetToSteps(timeline: ForecastTimeline, target: number): number | FormulaError {
  if (timeline.kind === 'numeric') {
    const horizon = (target - (timeline.origin + (timeline.count - 1) * timeline.step)) / timeline.step;
    const whole = Math.round(horizon);
    const steps = Math.abs(horizon - whole) * 1000 <= 1 ? whole : horizon;
    return timeline.count - 1 + Math.trunc(steps) < 0 ? error('#NUM!') : steps;
  }

  const maxSerial = timeline.dateSystem === '1904' ? 2_957_003 : 2_958_465;
  const minSerial = timeline.dateSystem === '1904' ? 0 : 1;
  if (!Number.isFinite(target) || target < minSerial || target > maxSerial) {
    return error('#NUM!');
  }
  const sysNum = timeline.dateSystem === '1904' ? 1904 : 1900;
  const [ty, tm] = excelDateParts(Math.floor(target), sysNum);
  const approxMonths = (ty - timeline.originYear) * 12 + (tm - timeline.originMonth);
  let k = Math.floor(approxMonths / timeline.monthStep);
  let guard = 0;
  while (guard++ < 16 && timelineSlotSerial(timeline, k) > target) k--;
  guard = 0;
  while (guard++ < 16 && timelineSlotSerial(timeline, k + 1) <= target) k++;

  const s0 = timelineSlotSerial(timeline, k);
  const s1 = timelineSlotSerial(timeline, k + 1);
  const frac = s1 > s0 ? (target - s0) / (s1 - s0) : 0;
  const horizon = (k + frac) - (timeline.count - 1);
  const whole = Math.round(horizon);
  const steps = Math.abs(horizon - whole) * 1000 <= 1 ? whole : horizon;
  return timeline.count - 1 + Math.trunc(steps) < 0 ? error('#NUM!') : steps;
}

function aggregateGroup(values: readonly number[], nonEmptyCount: number, kind: number): number {
  if (kind === 3) return nonEmptyCount;
  if (kind === 2) return values.length;
  if (!values.length) return Number.NaN;
  if (kind === 4) return Math.max(...values);
  if (kind === 6) return Math.min(...values);
  if (kind === 7) return values.reduce((sum, value) => sum + value, 0);
  if (kind === 5) {
    const sorted = [...values].sort((left, right) => left - right);
    const mid = sorted.length >>> 1;
    return sorted.length % 2 === 1 ? sorted[mid]! : (sorted[mid - 1]! + sorted[mid]!) / 2;
  }
  let sum = 0;
  for (const v of values) sum += v;
  return sum / values.length;
}

function computeCalendarStepDays(timeline: Extract<ForecastTimeline, { kind: 'calendar' }>, slots: number): number {
  const diffs: number[] = [];
  for (let i = 1; i <= slots; i++) {
    diffs.push(timelineSlotSerial(timeline, i) - timelineSlotSerial(timeline, i - 1));
  }
  diffs.sort((a, b) => a - b);
  const min = diffs[0]!;
  const max = diffs[diffs.length - 1]!;
  if (timeline.monthStep === 2) {
    return (min + max) / 2;
  }
  if (timeline.monthStep >= 3) {
    return min;
  }
  const mid = diffs.length >>> 1;
  return diffs.length % 2 === 1 ? diffs[mid]! : diffs[mid]! ;
}

function detectCalendarTimeline(
  stamps: readonly number[],
  dateSystem: '1900' | '1904',
): { readonly timeline: Extract<ForecastTimeline, { kind: 'calendar' }>; readonly slotIndices: readonly number[] } | null {
  const maxSerial = dateSystem === '1904' ? 2_957_003 : 2_958_465;
  const minSerial = dateSystem === '1904' ? 0 : 1;
  for (const s of stamps) {
    if (!Number.isFinite(s) || s < minSerial || s > maxSerial) return null;
  }
  const timeOfDay = stamps[0]! - Math.floor(stamps[0]!);
  for (const s of stamps) {
    const tod = s - Math.floor(s);
    if (Math.abs(tod - timeOfDay) > 1e-6) return null;
  }

  const sysNum = dateSystem === '1904' ? 1904 : 1900;
  const parts = stamps.map(s => excelDateParts(Math.floor(s), sysNum));
  const [y0, m0, d0] = parts[0]!;
  const monthOffsets: number[] = [0];
  for (let i = 1; i < parts.length; i++) {
    const [y, m] = parts[i]!;
    const offset = (y - y0) * 12 + (m - m0);
    if (offset <= monthOffsets[i - 1]!) return null;
    monthOffsets.push(offset);
  }

  let monthStep = monthOffsets[1]!;
  for (let i = 2; i < monthOffsets.length; i++) {
    monthStep = gcd(monthStep, monthOffsets[i]!);
  }
  if (monthStep < 1) return null;

  const allEom = parts.every(([y, m, d]) => d === daysInMonth(y, m));
  const distinctEomDays = new Set(parts.map(([y, m]) => daysInMonth(y, m))).size;
  const eom = allEom && (distinctEomDays > 1 || d0 >= 28);

  let anchorDay = d0;
  if (!eom) {
    const maxDay = Math.max(...parts.map(([, , d]) => d));
    const shorterAreEom = parts.every(([y, m, d]) => d === maxDay || d === daysInMonth(y, m));
    anchorDay = shorterAreEom ? maxDay : d0;
  }

  for (let i = 0; i < parts.length; i++) {
    const expected = addCalendarMonthsSerial(y0, m0, anchorDay, eom, monthOffsets[i]!, dateSystem) + timeOfDay;
    if (Math.abs(expected - stamps[i]!) > 1e-6) return null;
  }

  const slots = monthOffsets[monthOffsets.length - 1]! / monthStep;
  if (!Number.isInteger(slots) || slots < 1 || slots > 100_000) return null;

  const base: Extract<ForecastTimeline, { kind: 'calendar' }> = {
    kind: 'calendar',
    origin: stamps[0]!,
    step: 0,
    count: slots + 1,
    monthStep,
    originYear: y0,
    originMonth: m0,
    originDay: anchorDay,
    eom,
    timeOfDay,
    dateSystem,
  };
  const step = computeCalendarStepDays(base, slots);
  return {
    timeline: { ...base, step },
    slotIndices: monthOffsets.map(o => o / monthStep),
  };
}

export function prepareForecastTimeline(
  entries: readonly TimelineEntry[],
  completion: number,
  aggregation: number,
  dateSystem: '1900' | '1904' = '1900',
): PreparedForecastSeries | FormulaError {
  if (!entries.length) return error('#N/A');
  const groups = new Map<number, { nums: number[]; nonEmpty: number }>();
  for (const entry of entries) {
    const bucket = groups.get(entry.time) ?? { nums: [], nonEmpty: 0 };
    if (entry.value !== null) bucket.nums.push(entry.value);
    if (entry.nonEmpty) bucket.nonEmpty++;
    groups.set(entry.time, bucket);
  }

  const stamps = [...groups.keys()].sort((left, right) => left - right);
  if (stamps.length < 2) return error('#DIV/0!');

  const observed = new Map<number, number>();
  for (const stamp of stamps) {
    const bucket = groups.get(stamp)!;
    const aggregated = aggregateGroup(bucket.nums, bucket.nonEmpty, aggregation);
    if (Number.isFinite(aggregated)) observed.set(stamp, aggregated);
  }

  // 1. Try uniform numeric step
  let minStep = Infinity;
  for (let i = 1; i < stamps.length; i++) {
    minStep = Math.min(minStep, stamps[i]! - stamps[i - 1]!);
  }
  const origin = stamps[0]!;
  const last = stamps[stamps.length - 1]!;
  let timeline: ForecastTimeline | null = null;
  const slotMap = new Map<number, number>();

  if (minStep > 0) {
    const slots = Math.round((last - origin) / minStep);
    const fitsNumeric =
      slots >= 1 &&
      slots <= 100_000 &&
      Math.abs(origin + slots * minStep - last) <= 1e-6 * (1 + Math.abs(last)) &&
      stamps.every(s => {
        const idx = Math.round((s - origin) / minStep);
        return Math.abs(origin + idx * minStep - s) <= 1e-6 * (1 + Math.abs(s));
      });
    if (fitsNumeric) {
      timeline = { kind: 'numeric', origin, step: minStep, count: slots + 1 };
      for (const s of stamps) {
        const idx = Math.round((s - origin) / minStep);
        const v = observed.get(s);
        if (v !== undefined) slotMap.set(idx, v);
      }
    }
  }

  // 2. Fall back to calendar-step detection (monthly, EOM, bi-monthly, quarterly, semi-annual, yearly)
  if (!timeline) {
    const cal = detectCalendarTimeline(stamps, dateSystem);
    if (!cal) return error('#NUM!');
    timeline = cal.timeline;
    for (let i = 0; i < stamps.length; i++) {
      const v = observed.get(stamps[i]!);
      if (v !== undefined) slotMap.set(cal.slotIndices[i]!, v);
    }
  }

  const totalSlots = timeline.count;
  const series: number[] = [];
  let missing = 0;
  for (let index = 0; index < totalSlots; index++) {
    const value = slotMap.get(index);
    if (value !== undefined) {
      series.push(value);
    } else {
      series.push(Number.NaN);
      missing++;
    }
  }

  // Excel rejects timelines with >= 30% missing points.
  if (missing * 10 >= totalSlots * 3) return error('#NUM!');

  if (completion === 1) {
    for (let index = 0; index < series.length; index++) {
      if (Number.isFinite(series[index]!)) continue;
      let previous = index - 1;
      while (previous >= 0 && !Number.isFinite(series[previous]!)) previous--;
      let next = index + 1;
      while (next < series.length && !Number.isFinite(series[next]!)) next++;
      if (previous < 0 || next >= series.length) return error('#NUM!');
      const weight = (index - previous) / (next - previous);
      series[index] = series[previous]! + weight * (series[next]! - series[previous]!);
    }
  } else {
    for (let index = 0; index < series.length; index++) {
      if (!Number.isFinite(series[index]!)) series[index] = 0;
    }
  }

  return { y: series, timeline };
}

/**
 * Automatic seasonality detector aligned with Excel's `FORECAST.ETS.SEASONALITY`.
 *
 * Returns `0` when no seasonality is detected (matching Excel).
 * Detrends linearly first so strong trends do not mask repeating seasonal patterns,
 * limits candidate lag to `floor(2 * n / 5)` (Excel's `n >= 2.5 * period` rule),
 * and uses overlap-normalized autocorrelation so longer periods are not attenuated.
 */
export function detectSeasonality(values: readonly number[]): number {
  const n = values.length;
  const maxLag = Math.min(8760, Math.floor((n * 2) / 5));
  if (maxLag < 2) return 0;

  let sx = 0;
  let sy = 0;
  let sxx = 0;
  let sxy = 0;
  for (let i = 0; i < n; i++) {
    sx += i;
    sy += values[i]!;
    sxx += i * i;
    sxy += i * values[i]!;
  }
  const meanY = sy / n;
  const den = n * sxx - sx * sx;
  const slope = den !== 0 ? (n * sxy - sx * sy) / den : 0;
  const intercept = (sy - slope * sx) / n;

  const r = new Array<number>(n);
  let ss = 0;
  let yss = 0;
  for (let i = 0; i < n; i++) {
    const res = values[i]! - (intercept + slope * i);
    r[i] = res;
    ss += res * res;
    const dy = values[i]! - meanY;
    yss += dy * dy;
  }
  if (ss <= 1e-12 * Math.max(1, yss)) return 0;

  const varR = ss / n;
  const acfLimit = Math.min(n - 2, maxLag + 1);
  const acf = new Array<number>(acfLimit + 1).fill(0);
  acf[0] = 1;
  for (let lag = 1; lag <= acfLimit; lag++) {
    let cov = 0;
    const count = n - lag;
    for (let i = lag; i < n; i++) {
      cov += r[i]! * r[i - lag]!;
    }
    acf[lag] = cov / count / varR;
  }

  let bestLag = 0;
  let best = 0;
  const peaks: number[] = [];
  for (let lag = 2; lag <= maxLag; lag++) {
    const score = acf[lag]!;
    const next = lag + 1 <= acfLimit ? acf[lag + 1]! : -Infinity;
    if (score > 0.35 && score > acf[lag - 1]! && score >= next) {
      peaks.push(lag);
      if (score > best) {
        best = score;
        bestLag = lag;
      }
    }
  }
  if (bestLag === 0) return 0;

  for (const d of peaks) {
    if (d < bestLag && bestLag % d === 0 && acf[d]! >= best * 0.85) {
      return d;
    }
  }
  return bestLag;
}
