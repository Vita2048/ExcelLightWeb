import { describe, expect, it } from 'vitest';
import {
  convertTextToColumnsCell,
  defaultTextToColumnsOptions,
  normalizeFixedBreaks,
  parseCustomNumber,
  parseExplicitDate,
  splitDelimitedLine,
  splitFixedWidthLine,
  splitTextToColumnsPreview,
  suggestFixedWidthBreaks,
} from '../../src/core/text-to-columns';

describe('Text to Columns pure core engine', () => {
  it('splits delimited lines across Tab, Semicolon, Comma, Space, Other, consecutive delimiters, and qualifiers', () => {
    const base = defaultTextToColumnsOptions().delimiters;

    expect(splitDelimitedLine('a\tb\tc', base, false, '"')).toEqual(['a', 'b', 'c']);

    expect(
      splitDelimitedLine('"Smith, John",00123,"He said ""hi""",42.5', { ...base, tab: false, comma: true }, false, '"'),
    ).toEqual(['Smith, John', '00123', 'He said "hi"', '42.5']);

    expect(
      splitDelimitedLine("'a;b';c", { ...base, tab: false, semicolon: true }, false, "'"),
    ).toEqual(['a;b', 'c']);

    expect(
      splitDelimitedLine('"a,b",c', { ...base, tab: false, comma: true }, false, ''),
    ).toEqual(['"a', 'b"', 'c']);

    expect(
      splitDelimitedLine('alpha   beta\t gamma', { ...base, tab: true, space: true }, true, '"'),
    ).toEqual(['alpha', 'beta', 'gamma']);

    expect(
      splitDelimitedLine('alpha,,beta', { ...base, tab: false, comma: true }, false, '"'),
    ).toEqual(['alpha', '', 'beta']);

    expect(
      splitDelimitedLine('alpha,,beta', { ...base, tab: false, comma: true }, true, '"'),
    ).toEqual(['alpha', 'beta']);

    expect(
      splitDelimitedLine('x|y|z', { ...base, tab: false, other: true, otherChar: '|' }, false, '"'),
    ).toEqual(['x', 'y', 'z']);
  });

  it('normalizes fixed-width breaks, splits lines by character offsets, and suggests candidate breaks', () => {
    expect(normalizeFixedBreaks([10, 0, -2, 5, 10, 3.5])).toEqual([5, 10]);

    expect(splitFixedWidthLine('ID01  Alice   2026', [6, 14])).toEqual(['ID01  ', 'Alice   ', '2026']);
    expect(splitFixedWidthLine('Short', [10, 20])).toEqual(['Short', '', '']);

    const suggested = suggestFixedWidthBreaks([
      '001  Alpha   100',
      '002  Beta    250',
      '003  Gamma   300',
    ]);
    expect(suggested).toEqual([5, 13]);
  });

  it('builds split previews with unified column count', () => {
    const opts = {
      ...defaultTextToColumnsOptions(),
      delimiters: { ...defaultTextToColumnsOptions().delimiters, tab: false, comma: true },
    };
    const preview = splitTextToColumnsPreview(['a,b', 'c,d,e'], opts);
    expect(preview.columnCount).toBe(3);
    expect(preview.rows).toEqual([['a', 'b'], ['c', 'd', 'e']]);
  });

  it('parses numbers with custom decimal/thousands separators and trailing minus', () => {
    const standard = { decimalSeparator: '.', thousandsSeparator: ',', trailingMinus: true };
    expect(parseCustomNumber('1,234,567.89', standard)).toBe(1234567.89);
    expect(parseCustomNumber('42.50-', standard)).toBe(-42.5);
    expect(parseCustomNumber('1.5e-3', standard)).toBe(0.0015);
    expect(parseCustomNumber('1,2', standard)).toBeUndefined();

    const european = { decimalSeparator: ',', thousandsSeparator: '.', trailingMinus: true };
    expect(parseCustomNumber('1.234,56', european)).toBe(1234.56);
    expect(parseCustomNumber('98,75-', european)).toBe(-98.75);

    const noTrailing = { decimalSeparator: '.', thousandsSeparator: ',', trailingMinus: false };
    expect(parseCustomNumber('42-', noTrailing)).toBeUndefined();
  });

  it('parses all six explicit Excel date orders including compact 8-digit and 6-digit strings', () => {
    const serial20260315 = parseExplicitDate('2026-03-15', 'YMD');
    expect(serial20260315).toBeGreaterThan(46000);
    expect(parseExplicitDate('03/15/2026', 'MDY')).toBe(serial20260315);
    expect(parseExplicitDate('15.03.2026', 'DMY')).toBe(serial20260315);
    expect(parseExplicitDate('03/2026/15', 'MYD')).toBe(serial20260315);
    expect(parseExplicitDate('15/2026/03', 'DYM')).toBe(serial20260315);
    expect(parseExplicitDate('2026/15/03', 'YDM')).toBe(serial20260315);

    expect(parseExplicitDate('20260315', 'YMD')).toBe(serial20260315);
    expect(parseExplicitDate('15032026', 'DMY')).toBe(serial20260315);
    expect(parseExplicitDate('031526', 'MDY')).toBe(serial20260315);
    expect(parseExplicitDate('1900-02-29', 'YMD')).toBe(60);
    expect(parseExplicitDate('2026-02-30', 'YMD')).toBeUndefined();
  });

  it('converts cells by column format (General, Text, Date) without executing formulas', () => {
    const numOpts = defaultTextToColumnsOptions().numericOptions;

    expect(convertTextToColumnsCell('', { kind: 'general' }, numOpts)).toEqual({ content: { kind: 'blank' } });
    expect(convertTextToColumnsCell('=1+1', { kind: 'general' }, numOpts)).toEqual({
      content: { kind: 'text', value: '=1+1' },
    });
    expect(convertTextToColumnsCell('TRUE', { kind: 'general' }, numOpts)).toEqual({
      content: { kind: 'boolean', value: true },
    });
    expect(convertTextToColumnsCell('00123', { kind: 'text' }, numOpts)).toEqual({
      content: { kind: 'text', value: '00123' },
      numberFormat: '@',
    });
    expect(convertTextToColumnsCell('15/03/2026', { kind: 'date', order: 'DMY' }, numOpts)).toEqual({
      content: { kind: 'number', value: parseExplicitDate('15/03/2026', 'DMY')! },
      numberFormat: 'd/m/yyyy',
    });
    expect(convertTextToColumnsCell('not-a-date', { kind: 'date', order: 'MDY' }, numOpts)).toEqual({
      content: { kind: 'text', value: 'not-a-date' },
    });
  });
});
