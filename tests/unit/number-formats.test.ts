import { expect, it } from 'vitest';
import { formatCellValue, formatNumber } from '../../src/core/formats/cell-format';
import { isNumberFormat } from '../../src/core/formats/format-code';
import { explicitFormatLocale, formatLocales, withFormatLocale } from '../../src/core/formats/format-locales';
import { changeDecimals, commaStyle, customPresets, formatName, presets, specialLocales, typeChoices } from '../../src/core/formats/number-catalog';
import { parseTemporalEntry, parseTemporalWithFormat, temporalEntry } from '../../src/core/formats/temporal';

it('validates catalog codes and preserves the selected LCID across roundtrips', () => {
  for (const [category, code] of Object.entries(presets)) {
    expect(isNumberFormat(code), code).toBe(true);
    expect(formatName(code), code).toBe(category);
  }
  for (const { tag } of formatLocales) {
    for (const category of ['Date', 'Time'] as const) {
      for (const { code } of typeChoices(category, tag)) {
        expect(isNumberFormat(code), tag + ': ' + code).toBe(true);
        expect(explicitFormatLocale(code)?.tag).toBe(tag);
      }
    }
  }
  for (const tag of specialLocales) {
    for (const { code } of typeChoices('Special', tag)) {
      expect(isNumberFormat(code), code).toBe(true);
      expect(formatName(code), code).toBe('Special');
      expect(changeDecimals(code, 1), code).toBe(code);
    }
  }
  expect(withFormatLocale('[$-405]dd.mm.yyyy', 'en-US')).toBe('[$-409]dd.mm.yyyy');
  expect(withFormatLocale('0" [$-405]"', 'en-US')).toBe('[$-409]0" [$-405]"');
});

it('rewrites decimal precision without changing grouping, literals, section conditions and exponents', () => {
  expect(changeDecimals(undefined, 1)).toBe('0.0');
  expect(changeDecimals('#,##0.00;[Red](#,##0.00)', 1)).toBe('#,##0.000;[Red](#,##0.000)');
  expect(changeDecimals('0.00E+00', -1)).toBe('0.0E+00');
  expect(changeDecimals('0".00"\\0', 1)).toBe('0.0".00"\\0');
  expect(changeDecimals('[>=10]0.0;[Red](0.0)', -1)).toBe('[>=10]0;[Red](0)');
  expect(changeDecimals(commaStyle, 1)).toBe('_(* #,##0.000_);_(* (#,##0.000);_(* "-"??_);_(@_)');
  for (const code of ['# ?/?', '[$-405]dd.mm.yyyy', '[h]:mm:ss', '@', '[$-409]00000']) {
    expect(changeDecimals(code, 1)).toBe(code);
  }
});

it('rejects malformed format codes and safely formats zero in scientific notation', () => {
  for (const code of ['', '0\n', '0.0"missing', '0\\', '0[Red', '0]', '[]', '0_', '0*', '[<abc]0', '0;0;0;@;0', '0'.repeat(129)]) {
    expect(isNumberFormat(code), code).toBe(false);
  }
  expect(formatNumber(0, '0.00E+00')).toEqual({ text: '0.00E+00' });
});

it('supports unquoted literal characters, conditional/indexed colors, text formats, and standard custom presets', () => {
  for (const code of ['P#', 'Q0', '0K', '0.00 pcs', ...customPresets]) {
    expect(isNumberFormat(code), code).toBe(true);
  }
  expect(formatNumber(5, 'P#')).toEqual({ text: 'P5' });
  expect(formatNumber(0, 'P#')).toEqual({ text: 'P' });
  expect(formatNumber(7, 'Q0')).toEqual({ text: 'Q7' });
  expect(formatNumber(12, '0K')).toEqual({ text: '12K' });
  expect(formatNumber(12.34, '0.00 pcs')).toEqual({ text: '12.34 pcs' });
  expect(changeDecimals('P#', 1)).toBe('P#.0');
  expect(changeDecimals('0.00 pcs', 1)).toBe('0.000 pcs');

  expect(formatNumber(-5, '[Red][<0]0;[Green][>=0]0')).toEqual({ text: '5', color: 'FF0000' });
  expect(formatNumber(5, '[Red][<0]0;[Green][>=0]0')).toEqual({ text: '5', color: '008000' });
  expect(formatNumber(42, '[Color3]0')).toEqual({ text: '42', color: 'FF0000' });
  expect(formatNumber(42, '[Color10]0')).toEqual({ text: '42', color: '008000' });

  const textCell = (value: string, numberFormat?: string) => ({
    id: 'c1', row: 1, column: 1, content: { kind: 'text' as const, value },
    ...(numberFormat !== undefined && { style: { numberFormat } }),
  });
  expect(formatCellValue(textCell('123', '"ID-"@'))).toEqual({ text: 'ID-123' });
  expect(formatCellValue(textCell('42', 'P@'))).toEqual({ text: 'P42' });
  expect(formatCellValue(textCell('hello', '[Blue]@'))).toEqual({ text: 'hello', color: '0000FF' });
  expect(formatCellValue(textCell('ok', '0;0;0;"Note: "@'))).toEqual({ text: 'Note: ok' });
  expect(formatCellValue(textCell('plain', '0.00'))).toEqual({ text: 'plain' });
  expect(formatCellValue({
    id: 'e1', row: 1, column: 1, content: { kind: 'formula', source: '=1/0' },
    cache: { kind: 'error', value: '#DIV/0!' }, style: { numberFormat: '0.00' },
  })).toEqual({ text: '#DIV/0!' });
  expect(formatCellValue({ id: 'b1', row: 1, column: 1, content: { kind: 'boolean', value: true } })).toEqual({ text: 'TRUE' });
  expect(formatCellValue({ id: 'b2', row: 1, column: 1, content: { kind: 'boolean', value: false } })).toEqual({ text: 'FALSE' });
});

it('round-trips leap-day and localized temporal entry, rejects overflow, and retains hidden dates', () => {
  const csDate = '[$-405]dd.mm.yyyy';
  const usTime = '[$-409]h:mm:ss';
  expect(parseTemporalEntry('29.02.1900 12:00:00', csDate)).toBe(60.5);
  expect(parseTemporalEntry('02/29/1900', usTime)).toBe(60);
  expect(parseTemporalEntry('1900-02-29T06:00', csDate)).toBe(60.25);
  expect(parseTemporalEntry('11.01.1900 6:00:00', csDate)).toBe(11.25);
  expect(parseTemporalEntry('3/14/2012', usTime)).toBe(40982);
  expect(parseTemporalEntry('14. března 2012', csDate)).toBe(40982);
  expect(parseTemporalEntry('14 March 2012', usTime)).toBe(40982);
  expect(parseTemporalEntry('29.02.1900 6:00:00', usTime)).toBe(60.25);
  const bulgarian = withFormatLocale('dd.mm.yyyy', 'bg-BG');
  expect(parseTemporalEntry(temporalEntry(40982.25, bulgarian)!, bulgarian)).toBe(40982.25);
  expect(parseTemporalEntry('12:30 AM', usTime)).toBe(1 / 48);
  expect(parseTemporalEntry('13:30:00', usTime)).toBe(.5625);
  expect(parseTemporalEntry('31.02.2024', csDate)).toBeUndefined();
  expect(parseTemporalEntry('25:00:00', usTime)).toBeUndefined();
  expect(temporalEntry(10, usTime)).toBe('1/10/1900 0:00:00');
  expect(temporalEntry(-1, csDate)).toBeUndefined();
  expect(temporalEntry(2_958_466, csDate)).toBeUndefined();
  expect(parseTemporalEntry('3/14/2012', '0.00" days"')).toBeUndefined();
});

it('parses typed dates and times in General cells while rejecting non-dates', () => {
  const fixedNow = new Date(Date.UTC(2026, 0, 1));
  expect(parseTemporalWithFormat('1/2/2026', undefined, 'en-US', fixedNow)?.inferredFormat).toBe('M/d/yyyy'.toLowerCase());
  expect(parseTemporalWithFormat('1/2/2026', 'General', 'en-US', fixedNow)?.serial).toBe(46024);
  expect(parseTemporalWithFormat('1/2', undefined, 'en-US', fixedNow)).toEqual({ serial: 46024, inferredFormat: 'd-mmm' });
  expect(parseTemporalWithFormat('Jan 5', undefined, 'en-US', fixedNow)).toEqual({ serial: 46027, inferredFormat: 'd-mmm' });
  expect(parseTemporalWithFormat('5-Jan-2026', undefined, 'en-US', fixedNow)).toEqual({ serial: 46027, inferredFormat: 'd-mmm-yy' });
  expect(parseTemporalWithFormat('2026-01-15', undefined, 'en-US', fixedNow)).toEqual({ serial: 46037, inferredFormat: 'yyyy-mm-dd' });
  expect(parseTemporalWithFormat('12:30', undefined, 'en-US', fixedNow)).toEqual({ serial: 12.5 / 24, inferredFormat: 'h:mm' });
  expect(parseTemporalWithFormat('12:30 PM', undefined, 'en-US', fixedNow)).toEqual({ serial: 12.5 / 24, inferredFormat: 'h:mm AM/PM' });
  expect(parseTemporalWithFormat('1/2/2026 12:30', undefined, 'en-US', fixedNow)).toEqual({ serial: 46024 + 12.5 / 24, inferredFormat: 'm/d/yyyy h:mm' });
  expect(parseTemporalWithFormat('1,5', undefined, 'en-US', fixedNow)).toBeUndefined();
  expect(parseTemporalWithFormat('1/0', undefined, 'en-US', fixedNow)).toBeUndefined();
  expect(parseTemporalWithFormat('plan 5', undefined, 'en-US', fixedNow)).toBeUndefined();
  expect(parseTemporalWithFormat('--5', undefined, 'en-US', fixedNow)).toBeUndefined();
  expect(parseTemporalWithFormat('2/30/2026', undefined, 'en-US', fixedNow)).toBeUndefined();
});
