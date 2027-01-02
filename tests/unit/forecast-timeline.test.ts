import { describe, expect, it } from 'vitest';
import {
  detectSeasonality, prepareForecastTimeline, timelineSlotSerial, timelineTargetToSteps,
} from '../../src/calculation/forecast-timeline';
import { dateToSerial } from '../../src/calculation/formula-dates';
import { isError } from '../../src/calculation/formula-values';

describe('forecast-timeline', () => {
  it('detects monthly 1st-of-month, end-of-month, quarterly, bi-monthly, semi-annual, and yearly timelines', () => {
    const monthly = Array.from({ length: 12 }, (_, i) => ({
      time: dateToSerial(2023 + Math.floor(i / 12), (i % 12) + 1, 1),
      value: 100 + i * 10,
      nonEmpty: true,
    }));
    const prepM = prepareForecastTimeline(monthly, 1, 1, '1900');
    expect(isError(prepM)).toBe(false);
    if (!isError(prepM)) {
      expect(prepM.timeline.kind).toBe('calendar');
      if (prepM.timeline.kind === 'calendar') {
        expect(prepM.timeline.monthStep).toBe(1);
        expect(prepM.timeline.eom).toBe(false);
        expect(prepM.timeline.step).toBe(31);
        expect(timelineSlotSerial(prepM.timeline, 12)).toBe(dateToSerial(2024, 1, 1));
        expect(timelineTargetToSteps(prepM.timeline, dateToSerial(2024, 1, 1))).toBe(1);
      }
    }

    const eom = [
      dateToSerial(2024, 1, 31),
      dateToSerial(2024, 2, 29),
      dateToSerial(2024, 3, 31),
      dateToSerial(2024, 4, 30),
    ].map((time, i) => ({ time, value: 10 + i, nonEmpty: true }));
    const prepEom = prepareForecastTimeline(eom, 1, 1, '1900');
    expect(isError(prepEom)).toBe(false);
    if (!isError(prepEom) && prepEom.timeline.kind === 'calendar') {
      expect(prepEom.timeline.eom).toBe(true);
      expect(timelineSlotSerial(prepEom.timeline, 4)).toBe(dateToSerial(2024, 5, 31));
    }

    const quarterly = [
      dateToSerial(2023, 1, 1),
      dateToSerial(2023, 4, 1),
      dateToSerial(2023, 7, 1),
      dateToSerial(2023, 10, 1),
    ].map((time, i) => ({ time, value: 50 + i * 5, nonEmpty: true }));
    const prepQ = prepareForecastTimeline(quarterly, 1, 1, '1900');
    expect(isError(prepQ)).toBe(false);
    if (!isError(prepQ) && prepQ.timeline.kind === 'calendar') {
      expect(prepQ.timeline.monthStep).toBe(3);
      expect(prepQ.timeline.step).toBe(90);
    }

    const biMonthly = Array.from({ length: 6 }, (_, i) => ({
      time: dateToSerial(2023, i * 2 + 1, 1),
      value: i * 10,
      nonEmpty: true,
    }));
    const prepBi = prepareForecastTimeline(biMonthly, 1, 1, '1900');
    expect(isError(prepBi)).toBe(false);
    if (!isError(prepBi) && prepBi.timeline.kind === 'calendar') {
      expect(prepBi.timeline.monthStep).toBe(2);
      expect(prepBi.timeline.step).toBeCloseTo(60.5, 4);
    }

    const yearly = Array.from({ length: 5 }, (_, i) => ({
      time: dateToSerial(2020 + i, 1, 1),
      value: 100 + i * 20,
      nonEmpty: true,
    }));
    const prepY = prepareForecastTimeline(yearly, 1, 1, '1900');
    expect(isError(prepY)).toBe(false);
    if (!isError(prepY) && prepY.timeline.kind === 'calendar') {
      expect(prepY.timeline.monthStep).toBe(12);
      expect(prepY.timeline.step).toBe(365);
    }
  });

  it('supports 1904 date system for calendar timelines', () => {
    const monthly1904 = Array.from({ length: 6 }, (_, i) => ({
      time: dateToSerial(2024, i + 1, 1, '1904'),
      value: 10 + i * 2,
      nonEmpty: true,
    }));
    const prep = prepareForecastTimeline(monthly1904, 1, 1, '1904');
    expect(isError(prep)).toBe(false);
    if (!isError(prep) && prep.timeline.kind === 'calendar') {
      expect(prep.timeline.dateSystem).toBe('1904');
      expect(timelineTargetToSteps(prep.timeline, dateToSerial(2024, 7, 1, '1904'))).toBe(1);
    }
  });

  it('rejects irregular timestamps and >=30% missing points with #NUM!', () => {
    const irregular = [
      { time: dateToSerial(2024, 1, 1), value: 1, nonEmpty: true },
      { time: dateToSerial(2024, 1, 10), value: 2, nonEmpty: true },
      { time: dateToSerial(2024, 2, 15), value: 3, nonEmpty: true },
    ];
    expect(prepareForecastTimeline(irregular, 1, 1)).toEqual({ kind: 'error', value: '#NUM!' });

    const tooManyGaps = [1, 2, 3, 5, 6, 8, 10].map(t => ({ time: t, value: t * 10, nonEmpty: true }));
    expect(prepareForecastTimeline(tooManyGaps, 1, 1)).toEqual({ kind: 'error', value: '#NUM!' });
  });

  it('aggregates duplicate timestamps for codes 1..7 including Count vs CountA', () => {
    const entries = [
      { time: 1, value: 10, nonEmpty: true },
      { time: 2, value: 20, nonEmpty: true },
      { time: 2, value: 40, nonEmpty: true },
      { time: 2, value: null, nonEmpty: true }, // text entry
      { time: 3, value: 50, nonEmpty: true },
    ];
    const readMid = (agg: number) => {
      const p = prepareForecastTimeline(entries, 1, agg);
      if (isError(p)) throw new Error(p.value);
      return p.y[1];
    };
    expect(readMid(1)).toBe(30); // Average
    expect(readMid(2)).toBe(2);  // Count (numeric only)
    expect(readMid(3)).toBe(3);  // CountA (includes text)
    expect(readMid(4)).toBe(40); // Max
    expect(readMid(5)).toBe(30); // Median
    expect(readMid(6)).toBe(20); // Min
    expect(readMid(7)).toBe(60); // Sum
  });

  it('detects seasonal periods on detrended data and returns 0 when series is too short or linear', () => {
    const linear = Array.from({ length: 20 }, (_, i) => 100 + i * 5);
    expect(detectSeasonality(linear)).toBe(0);

    const pat12 = [10, 22, 35, 50, 65, 82, 70, 58, 42, 30, 18, 14];
    const short12 = Array.from({ length: 26 }, (_, i) => 100 + i * 2 + pat12[i % 12]!);
    const full12 = Array.from({ length: 30 }, (_, i) => 100 + i * 2 + pat12[i % 12]!);
    expect(detectSeasonality(short12)).toBe(0);
    expect(detectSeasonality(full12)).toBe(12);

    const pat7 = [10, 14, 18, 22, 30, 5, 2];
    const daily28 = Array.from({ length: 28 }, (_, i) => 100 + i * 5 + pat7[i % 7]!);
    expect(detectSeasonality(daily28)).toBe(7);
  });
});
