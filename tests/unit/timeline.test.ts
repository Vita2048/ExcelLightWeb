import { describe, expect, it } from 'vitest';
import {
  addDaysToIsoDate,
  buildTimelinePeriods,
  dateMatchesTimelineRange,
  excelSerialToIsoDate,
  formatTimelineSelectionLabel,
  isCustomTimelineStyle,
  isDateNumberFormat,
  isValidTimelineStyle,
  isoDateToExcelSerial,
  parsePivotDateValue,
  resolveTimelineStyle,
  timelineStyleElementKeys,
  timelineStyles,
  type CustomTimelineStyle,
} from '../../src/core/timeline';

describe('Timeline core model', () => {
  it('converts Excel 1900 serial dates accurately including serial 60', () => {
    expect(excelSerialToIsoDate(1)).toBe('1900-01-01');
    expect(excelSerialToIsoDate(59)).toBe('1900-02-28');
    expect(excelSerialToIsoDate(60)).toBe('1900-02-29');
    expect(excelSerialToIsoDate(61)).toBe('1900-03-01');
    expect(isoDateToExcelSerial('1900-02-29')).toBe(60);
    expect(isoDateToExcelSerial('2025-01-15')).toBe(45672);
    expect(excelSerialToIsoDate(45672)).toBe('2025-01-15');
    expect(excelSerialToIsoDate(0)).toBeUndefined();
    expect(excelSerialToIsoDate(Number.NaN)).toBeUndefined();
  });

  it('adds days across month/year boundaries and serial 60', () => {
    expect(addDaysToIsoDate('2025-01-31', 1)).toBe('2025-02-01');
    expect(addDaysToIsoDate('2025-01-01', -1)).toBe('2024-12-31');
    expect(addDaysToIsoDate('1900-02-29', 1)).toBe('1900-03-01');
  });

  it('detects date number formats while rejecting plain numbers and quoted tokens', () => {
    expect(isDateNumberFormat('yyyy-mm-dd')).toBe(true);
    expect(isDateNumberFormat('m/d/yyyy')).toBe(true);
    expect(isDateNumberFormat('dd.mm.yyyy')).toBe(true);
    expect(isDateNumberFormat('mmm yy')).toBe(true);
    expect(isDateNumberFormat('[$-409]d-mmm-yy')).toBe(true);
    expect(isDateNumberFormat('0.00')).toBe(false);
    expect(isDateNumberFormat('#,##0')).toBe(false);
    expect(isDateNumberFormat('General')).toBe(false);
    expect(isDateNumberFormat('@')).toBe(false);
    expect(isDateNumberFormat('"date" 0')).toBe(false);
  });

  it('parses date-formatted serials and ISO/locale date strings', () => {
    expect(parsePivotDateValue(45672, 'yyyy-mm-dd')).toBe('2025-01-15');
    expect(parsePivotDateValue(45672, '0.00')).toBeUndefined();
    expect(parsePivotDateValue('2025-03-07')).toBe('2025-03-07');
    expect(parsePivotDateValue('2025/03/07')).toBe('2025-03-07');
    expect(parsePivotDateValue('2025-03-07T14:30:00')).toBe('2025-03-07');
    expect(parsePivotDateValue('15.04.2025')).toBe('2025-04-15');
    expect(parsePivotDateValue('04/15/2025')).toBe('2025-04-15');
    expect(parsePivotDateValue('15/04/2025')).toBe('2025-04-15');
    expect(parsePivotDateValue('Jan 5, 2025')).toBe('2025-01-05');
    expect(parsePivotDateValue('5 Jan 2025')).toBe('2025-01-05');
    expect(parsePivotDateValue('not a date')).toBeUndefined();
    expect(parsePivotDateValue(null)).toBeUndefined();
  });

  it('builds contiguous periods for years, quarters, months, and days', () => {
    const years = buildTimelinePeriods('2023-06-15', '2025-02-01', 'years');
    expect(years.map(p => p.label)).toEqual(['2023', '2024', '2025']);
    expect(years[0]).toMatchObject({ startDate: '2023-01-01', endDate: '2023-12-31' });

    const quarters = buildTimelinePeriods('2024-08-10', '2025-02-01', 'quarters');
    expect(quarters.map(p => `${p.groupLabel}-${p.label}`)).toEqual(['2024-Q3', '2024-Q4', '2025-Q1']);
    expect(quarters[0]).toMatchObject({ startDate: '2024-07-01', endDate: '2024-09-30' });

    const months = buildTimelinePeriods('2024-11-12', '2025-02-03', 'months');
    expect(months.map(p => `${p.groupLabel}-${p.label}`)).toEqual(['2024-Nov', '2024-Dec', '2025-Jan', '2025-Feb']);
    expect(months[3]).toMatchObject({ startDate: '2025-02-01', endDate: '2025-02-28' });

    const days = buildTimelinePeriods('2025-01-30', '2025-02-02', 'days');
    expect(days.map(p => p.key)).toEqual(['2025-01-30', '2025-01-31', '2025-02-01', '2025-02-02']);
    expect(days[0]!.groupLabel).toBe('Jan 2025');
    expect(days[2]!.groupLabel).toBe('Feb 2025');
  });

  it('formats Excel-style selection labels and matches inclusive date ranges', () => {
    expect(formatTimelineSelectionLabel(undefined, undefined, 'months')).toBe('All Time Periods');
    expect(formatTimelineSelectionLabel('2025-01-01', '2025-12-31', 'years')).toBe('2025');
    expect(formatTimelineSelectionLabel('2024-01-01', '2025-12-31', 'years')).toBe('2024 - 2025');
    expect(formatTimelineSelectionLabel('2025-01-01', '2025-03-31', 'quarters')).toBe('Q1 2025');
    expect(formatTimelineSelectionLabel('2025-01-01', '2025-09-30', 'quarters')).toBe('Q1 2025 - Q3 2025');
    expect(formatTimelineSelectionLabel('2025-01-01', '2025-01-31', 'months')).toBe('Jan 2025');
    expect(formatTimelineSelectionLabel('2025-01-01', '2025-03-31', 'months')).toBe('Jan 2025 - Mar 2025');
    expect(formatTimelineSelectionLabel('2025-01-01', '2025-01-15', 'days')).toBe('Jan 1, 2025 - Jan 15, 2025');

    expect(dateMatchesTimelineRange('2025-01-15', '2025-01-01', '2025-01-31')).toBe(true);
    expect(dateMatchesTimelineRange('2025-02-01', '2025-01-01', '2025-01-31')).toBe(false);
    expect(dateMatchesTimelineRange('2025-02-01')).toBe(true);
  });

  it('provides 12 built-in styles and resolves custom 9-element timeline styles', () => {
    expect(timelineStyles).toHaveLength(12);
    expect(timelineStyles.filter(s => s.category === 'Light')).toHaveLength(6);
    expect(timelineStyles.filter(s => s.category === 'Dark')).toHaveLength(6);
    expect(timelineStyleElementKeys).toHaveLength(9);
    expect(timelineStyleElementKeys).not.toContain('unselectedTimeBlockSpace');

    expect(isValidTimelineStyle('TimeSlicerStyleLight1')).toBe(true);
    expect(isValidTimelineStyle('TimeSlicerStyleDark6')).toBe(true);
    expect(isValidTimelineStyle('BogusStyle')).toBe(false);

    const custom: CustomTimelineStyle = {
      id: 'CustomTimelineStyle_Teal',
      name: 'Teal Custom',
      elements: {
        wholeTimeline: { fillRgb: '112233', borderRgb: '445566' },
        header: { textRgb: 'AABBCC', bold: true },
        selectedTimeBlock: { fillRgb: '008080', borderRgb: '00FFFF' },
      },
    };
    expect(isCustomTimelineStyle(custom.id)).toBe(true);
    expect(isValidTimelineStyle(custom.id, [custom])).toBe(true);
    const resolved = resolveTimelineStyle(custom.id, [custom]);
    expect(resolved.category).toBe('Custom');
    expect(resolved.cardBg).toBe('#112233');
    expect(resolved.cardBorder).toBe('#445566');
    expect(resolved.headerText).toBe('#AABBCC');
    expect(resolved.headerBold).toBe(true);
    expect(resolved.selectedBlockBg).toBe('#008080');
    expect(resolved.selectedBlockBorder).toBe('#00FFFF');
  });
});
