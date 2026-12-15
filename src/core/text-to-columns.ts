import { parseTemporalEntry } from './formats/temporal';
import type { CellContent } from './workbook';

export type TextToColumnsMode = 'delimited' | 'fixedWidth';
export type TextToColumnsQualifier = '"' | "'" | '';
export type TextToColumnsDateOrder = 'MDY' | 'DMY' | 'YMD' | 'MYD' | 'DYM' | 'YDM';

export type TextToColumnsColumnFormat =
  | { readonly kind: 'general' }
  | { readonly kind: 'text' }
  | { readonly kind: 'date'; readonly order: TextToColumnsDateOrder }
  | { readonly kind: 'skip' };

export interface TextToColumnsDelimiters {
  readonly tab: boolean;
  readonly semicolon: boolean;
  readonly comma: boolean;
  readonly space: boolean;
  readonly other: boolean;
  readonly otherChar: string;
}

export interface TextToColumnsNumericOptions {
  readonly decimalSeparator: string;
  readonly thousandsSeparator: string;
  readonly trailingMinus: boolean;
}

export interface TextToColumnsOptions {
  readonly mode: TextToColumnsMode;
  readonly delimiters: TextToColumnsDelimiters;
  readonly consecutiveDelimitersAsOne: boolean;
  readonly textQualifier: TextToColumnsQualifier;
  readonly fixedBreaks: readonly number[];
  readonly columnFormats: readonly TextToColumnsColumnFormat[];
  readonly numericOptions: TextToColumnsNumericOptions;
}

export interface ParsedTextToColumnsCell {
  readonly content: CellContent;
  readonly numberFormat?: string;
}

export const textToColumnsDateOrders: readonly TextToColumnsDateOrder[] = Object.freeze([
  'MDY',
  'DMY',
  'YMD',
  'MYD',
  'DYM',
  'YDM',
]);

export function defaultTextToColumnsOptions(): TextToColumnsOptions {
  return {
    mode: 'delimited',
    delimiters: {
      tab: true,
      semicolon: false,
      comma: false,
      space: false,
      other: false,
      otherChar: '',
    },
    consecutiveDelimitersAsOne: false,
    textQualifier: '"',
    fixedBreaks: [],
    columnFormats: [],
    numericOptions: {
      decimalSeparator: '.',
      thousandsSeparator: ',',
      trailingMinus: true,
    },
  };
}

export function normalizeFixedBreaks(breaks: readonly number[]): number[] {
  const unique = new Set<number>();
  for (const value of breaks) {
    if (Number.isInteger(value) && value > 0) unique.add(value);
  }
  return [...unique].sort((a, b) => a - b);
}

/**
 * Infers candidate fixed-width column break positions from sampled non-empty lines
 * by finding character offsets where non-whitespace tokens consistently start after whitespace.
 */
export function suggestFixedWidthBreaks(lines: readonly string[]): number[] {
  const sample = lines.filter(line => line.trim().length > 0).slice(0, 200);
  if (sample.length === 0) return [];
  const maxLen = Math.max(...sample.map(line => line.length));
  if (maxLen < 2) return [];

  const breaks: number[] = [];
  for (let pos = 1; pos < maxLen; pos++) {
    let seenReachable = false;
    let seenTokenStart = false;
    let allCleanBoundary = true;
    for (const line of sample) {
      if (line.length <= pos) continue;
      seenReachable = true;
      const prev = line[pos - 1]!;
      const curr = line[pos]!;
      const prevSpace = prev === ' ' || prev === '\t';
      const currSpace = curr === ' ' || curr === '\t';
      if (!prevSpace && !currSpace) {
        allCleanBoundary = false;
        break;
      }
      if (prevSpace && !currSpace) {
        seenTokenStart = true;
      }
    }
    if (seenReachable && seenTokenStart && allCleanBoundary) {
      breaks.push(pos);
    }
  }
  return breaks;
}

function buildDelimiterSet(delimiters: TextToColumnsDelimiters): Set<string> {
  const active = new Set<string>();
  if (delimiters.tab) active.add('\t');
  if (delimiters.semicolon) active.add(';');
  if (delimiters.comma) active.add(',');
  if (delimiters.space) active.add(' ');
  if (delimiters.other && delimiters.otherChar.length > 0) {
    active.add(delimiters.otherChar[0]!);
  }
  return active;
}

export function splitDelimitedLine(
  line: string,
  delimiters: TextToColumnsDelimiters,
  consecutiveAsOne: boolean,
  qualifier: TextToColumnsQualifier,
): string[] {
  if (line.length === 0) return [''];
  const active = buildDelimiterSet(delimiters);
  if (active.size === 0) return [line];

  const fields: string[] = [];
  let i = 0;

  while (i <= line.length) {
    if (i === line.length) {
      fields.push('');
      break;
    }

    let field = '';
    if (qualifier !== '' && line[i] === qualifier) {
      i++;
      while (i < line.length) {
        if (line[i] === qualifier) {
          if (i + 1 < line.length && line[i + 1] === qualifier) {
            field += qualifier;
            i += 2;
            continue;
          }
          i++;
          break;
        }
        field += line[i]!;
        i++;
      }
      while (i < line.length && !active.has(line[i]!)) {
        field += line[i]!;
        i++;
      }
    } else {
      while (i < line.length && !active.has(line[i]!)) {
        field += line[i]!;
        i++;
      }
    }

    fields.push(field);

    if (i >= line.length) break;

    if (active.has(line[i]!)) {
      i++;
      if (consecutiveAsOne) {
        while (i < line.length && active.has(line[i]!)) {
          i++;
        }
      }
    }
  }

  return fields;
}

export function splitFixedWidthLine(line: string, breaks: readonly number[]): string[] {
  const normalized = normalizeFixedBreaks(breaks);
  if (normalized.length === 0) return [line];
  const fields: string[] = [];
  let start = 0;
  for (const bp of normalized) {
    if (start >= line.length) {
      fields.push('');
    } else {
      fields.push(line.slice(start, Math.min(bp, line.length)));
    }
    start = bp;
  }
  fields.push(start < line.length ? line.slice(start) : '');
  return fields;
}

export function splitTextToColumnsPreview(
  lines: readonly string[],
  options: TextToColumnsOptions,
): { readonly rows: readonly (readonly string[])[]; readonly columnCount: number } {
  const normalizedBreaks = options.mode === 'fixedWidth' ? normalizeFixedBreaks(options.fixedBreaks) : [];
  const rows = lines.map(line =>
    options.mode === 'delimited'
      ? splitDelimitedLine(line, options.delimiters, options.consecutiveDelimitersAsOne, options.textQualifier)
      : splitFixedWidthLine(line, normalizedBreaks),
  );
  const columnCount = rows.reduce((max, row) => Math.max(max, row.length), 1);
  return { rows, columnCount };
}

function parseTrailingClock(text: string): number | undefined {
  const match = /^(\d{1,2}):(\d{2})(?::(\d{2})(?:([.,]\d{1,7}))?)?(?:\s*([ap])m)?$/iu.exec(text.trim());
  if (!match) return undefined;
  const [, hour, minute, second, fraction, period] = match;
  const h = Number(hour);
  const m = Number(minute);
  const s = Number(second ?? 0);
  if (m > 59 || s > 59 || (period ? h < 1 || h > 12 : h > 23)) return undefined;
  const hours = period ? (h % 12) + (period.toLowerCase() === 'p' ? 12 : 0) : h;
  const frac = fraction ? Number(fraction.replace(',', '.')) : 0;
  return (hours * 3600 + m * 60 + s + frac) / 86_400;
}

export function parseExplicitDate(text: string, order: TextToColumnsDateOrder): number | undefined {
  const trimmed = text.trim();
  if (!trimmed) return undefined;

  const timeMatch = /^(.+?)(?:[ T](\d{1,2}:\d{2}.*))?$/u.exec(trimmed);
  if (!timeMatch) return undefined;

  const datePart = timeMatch[1]!.trim();
  const timeFraction = timeMatch[2] !== undefined ? parseTrailingClock(timeMatch[2]) : 0;
  if (timeFraction === undefined) return undefined;

  let tokens: string[];
  if (/^\d{8}$/u.test(datePart)) {
    let cursor = 0;
    tokens = [];
    for (const part of order) {
      const width = part === 'Y' ? 4 : 2;
      tokens.push(datePart.slice(cursor, cursor + width));
      cursor += width;
    }
  } else if (/^\d{6}$/u.test(datePart)) {
    tokens = [datePart.slice(0, 2), datePart.slice(2, 4), datePart.slice(4, 6)];
  } else {
    tokens = datePart.split(/[\s./-]+/u).filter(Boolean);
    if (tokens.length !== 3 || tokens.some(tok => !/^\d+$/u.test(tok))) return undefined;
  }

  const yearText = tokens[order.indexOf('Y')]!;
  const monthText = tokens[order.indexOf('M')]!;
  const dayText = tokens[order.indexOf('D')]!;

  if (yearText.length !== 2 && yearText.length !== 4) return undefined;
  const rawYear = Number(yearText);
  const year = yearText.length === 2 ? rawYear + (rawYear <= 49 ? 2000 : 1900) : rawYear;
  const month = Number(monthText);
  const day = Number(dayText);

  if (year < 1900 || year > 9999 || month < 1 || month > 12 || day < 1 || day > 31) return undefined;
  if (year === 1900 && month === 2 && day === 29) return 60 + timeFraction;

  const stamp = Date.UTC(year, month - 1, day);
  const check = new Date(stamp);
  if (check.getUTCFullYear() !== year || check.getUTCMonth() !== month - 1 || check.getUTCDate() !== day) {
    return undefined;
  }
  const daySerial = (stamp - Date.UTC(1899, 11, 31)) / 86_400_000 + (stamp >= Date.UTC(1900, 2, 1) ? 1 : 0);
  return daySerial + timeFraction;
}

function escapeRegExp(literal: string): string {
  return literal.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
}

export function parseCustomNumber(text: string, options: TextToColumnsNumericOptions): number | undefined {
  let trimmed = text.trim();
  if (!trimmed) return undefined;

  let sign = '';
  if (options.trailingMinus && trimmed.endsWith('-') && !trimmed.startsWith('-') && !trimmed.startsWith('+')) {
    sign = '-';
    trimmed = trimmed.slice(0, -1).trim();
    if (!trimmed) return undefined;
  } else if (trimmed.startsWith('-') || trimmed.startsWith('+')) {
    sign = trimmed[0]!;
    trimmed = trimmed.slice(1).trim();
    if (!trimmed) return undefined;
  }

  const expMatch = /^(.+?)([eE][+-]?\d+)$/u.exec(trimmed);
  let mantissa = expMatch ? expMatch[1]! : trimmed;
  const exponent = expMatch ? expMatch[2]! : '';

  const decimalSep = options.decimalSeparator.length > 0 ? options.decimalSeparator[0]! : '.';
  const thousandsSep =
    options.thousandsSeparator.length > 0 && options.thousandsSeparator[0]! !== decimalSep
      ? options.thousandsSeparator[0]!
      : '';

  const decIdx = mantissa.indexOf(decimalSep);
  if (decIdx >= 0 && mantissa.indexOf(decimalSep, decIdx + 1) >= 0) {
    return undefined;
  }

  let intPart = decIdx >= 0 ? mantissa.slice(0, decIdx) : mantissa;
  const fracPart = decIdx >= 0 ? mantissa.slice(decIdx + 1) : undefined;

  if (fracPart !== undefined && !/^\d*$/u.test(fracPart)) {
    return undefined;
  }

  if (thousandsSep && intPart.includes(thousandsSep)) {
    const groupedPattern = new RegExp(`^\\d{1,3}(?:${escapeRegExp(thousandsSep)}\\d{3})+$`, 'u');
    if (!groupedPattern.test(intPart)) return undefined;
    intPart = intPart.split(thousandsSep).join('');
  } else if (!/^\d*$/u.test(intPart)) {
    return undefined;
  }

  if (intPart.length === 0 && (fracPart === undefined || fracPart.length === 0)) {
    return undefined;
  }

  const canonical = `${sign}${intPart || '0'}${fracPart !== undefined ? '.' + fracPart : ''}${exponent}`;
  const value = Number(canonical);
  return Number.isFinite(value) ? value : undefined;
}

export function dateFormatForOrder(order: TextToColumnsDateOrder): string {
  switch (order) {
    case 'MDY':
    case 'MYD':
      return 'm/d/yyyy';
    case 'DMY':
    case 'DYM':
      return 'd/m/yyyy';
    case 'YMD':
    case 'YDM':
      return 'yyyy-mm-dd';
  }
}

export function convertTextToColumnsCell(
  raw: string,
  format: TextToColumnsColumnFormat,
  numericOptions: TextToColumnsNumericOptions,
  locale?: string,
): ParsedTextToColumnsCell {
  if (raw === '') return { content: { kind: 'blank' } };
  if (format.kind === 'text') {
    return { content: { kind: 'text', value: raw }, numberFormat: '@' };
  }
  if (format.kind === 'date') {
    const serial = parseExplicitDate(raw, format.order);
    if (serial !== undefined) {
      return { content: { kind: 'number', value: serial }, numberFormat: dateFormatForOrder(format.order) };
    }
    return { content: { kind: 'text', value: raw } };
  }

  const trimmed = raw.trim();
  if (trimmed === '') return { content: { kind: 'text', value: raw } };
  if (trimmed.startsWith('=')) return { content: { kind: 'text', value: raw } };

  const num = parseCustomNumber(trimmed, numericOptions);
  if (num !== undefined) {
    return { content: { kind: 'number', value: num } };
  }
  if (/^(?:true|false)$/iu.test(trimmed)) {
    return { content: { kind: 'boolean', value: trimmed.toLowerCase() === 'true' } };
  }
  if (/[-/.:a-zA-Z]/u.test(trimmed)) {
    const serial = parseTemporalEntry(trimmed, 'yyyy-mm-dd', locale);
    if (serial !== undefined) {
      const isTimeOnly = /^\d{1,2}:\d{2}/u.test(trimmed) && serial >= 0 && serial < 1;
      return {
        content: { kind: 'number', value: serial },
        numberFormat: isTimeOnly ? 'h:mm' : 'yyyy-mm-dd',
      };
    }
  }
  return { content: { kind: 'text', value: raw } };
}
