import { excelDateParts } from '../date-serial-probe';
import { temporalParts, type FormatToken } from './format-code';
import { explicitFormatLocale, formatLocale } from './format-locales';

const dayMs = 86_400_000;
const tickSecond = 10_000_000;
const tickDay = tickSecond * 86_400;
const maxSerial = 2_958_466;
const pad = (value: number, width = 2) => String(value).padStart(width, '0');
const names = new Map<string, Intl.DateTimeFormat>();

function nameOf(date: Date, locale: string, part: 'month' | 'weekday' | 'era', width: 'long' | 'short'): string {
  const key = [locale, part, width].join(':');
  let formatter = names.get(key);
  if (!formatter) {
    formatter = new Intl.DateTimeFormat(locale, { [part]: width, calendar: 'gregory', timeZone: 'UTC' });
    names.set(key, formatter);
  }
  return formatter.formatToParts(date).find(piece => piece.type === part)?.value ?? formatter.format(date);
}

export function temporalDisplay(serial: number, tokens: readonly FormatToken[], locale: string,
  literal: (token: FormatToken) => string, dateSystem: '1900' | '1904' = '1900'): string | undefined {
  // Ordinary Excel dates follow the COM convention for negative serial fractions.
  const elapsed = tokens.some(token => token.kind === 'elapsed');
  const magnitude = Math.abs(serial);
  const whole = Math.trunc(elapsed ? magnitude : serial);
  const fraction = magnitude - Math.floor(magnitude);
  const milliseconds = Math.min(dayMs - 1, Math.round(fraction * dayMs));
  const hours = Math.floor(milliseconds / 3_600_000);
  const minutes = Math.floor(milliseconds / 60_000) % 60;
  const seconds = Math.floor(milliseconds / 1000) % 60;
  if (!elapsed && (whole >= maxSerial || whole < -693593)) return;
  const is1904 = dateSystem === '1904';
  const [year, month, day] = elapsed
    ? [1900, 1, 1]
    : is1904
      ? excelDateParts(whole, 1904)
      : whole === 0
        ? [1900, 1, 0]
        : excelDateParts(whole < 0 ? whole + 1 : whole);
  const date = new Date(0);
  date.setUTCFullYear(year, month - 1, !is1904 && whole === 60 ? 28 : day || 1);
  const twelveHour = tokens.some(token => token.kind === 'period');
  const totalSeconds = whole * 86_400 + Math.floor(milliseconds / 1000);
  if (!Number.isFinite(totalSeconds)) return;
  let lastDate = '';
  let prefix = elapsed && serial < 0 ? '-' : '';
  for (let index = 0; index < tokens.length; index++) {
    const token = tokens[index]!;
    const { kind, text } = token;
    if (kind === 'period') {
      prefix += text.toLowerCase() === 'a/p' ? text[hours < 12 ? 0 : 2] : hours < 12 ? 'AM' : 'PM';
      continue;
    }
    if (kind === 'elapsed') {
      lastDate = text[0]!;
      const unit = lastDate === 'h' ? 3600 : lastDate === 'm' ? 60 : 1;
      prefix += pad(Math.floor(totalSeconds / unit), text.length);
      continue;
    }
    if (kind === 'symbol' && text === '.' && tokens[index + 1]?.kind === 'digit' && tokens[index + 1]?.text === '0') {
      let places = 0;
      while (tokens[index + 1]?.kind === 'digit' && tokens[index + 1]?.text === '0') { index++; places++; }
      prefix += '.' + pad(milliseconds % 1000, places);
      continue;
    }
    if (kind !== 'date') { prefix += kind === 'digit' ? token.raw : literal(token); continue; }
    const width = text.length;
    const unit = text[0]!;
    switch (unit) {
      case 'g': prefix += nameOf(date, locale, 'era', 'short'); break;
      case 'y': prefix += width < 3 ? pad(year % 100) : pad(year, 4); break;
      case 'd': prefix += width > 2 ? nameOf(date, locale, 'weekday', width === 3 ? 'short' : 'long') : pad(day, width); break;
      case 'h': prefix += pad(twelveHour ? hours % 12 || 12 : hours, width); break;
      case 's': prefix += pad(seconds, width); break;
      case 'm': {
        const next = tokens.slice(index + 1).find(part => part.kind === 'date' || part.kind === 'elapsed');
        if (width <= 2) prefix += pad(lastDate === 'h' || next?.text.startsWith('s') ? minutes : month, width);
        else if (width === 3) prefix += nameOf(date, locale, 'month', 'short');
        else {
          const monthName = nameOf(date, locale, 'month', 'long');
          prefix += width === 5 ? [...monthName][0] : monthName;
        }
        break;
      }
    }
    lastDate = unit;
  }
  return prefix;
}

function entryDate(serial: number, pattern: string, dateSystem: '1900' | '1904' = '1900') {
  const [year, month, day] = excelDateParts(serial, dateSystem === '1904' ? 1904 : 1900);
  return pattern.replace(/"([^"]*)"|yyyy|MM|dd|M|d/gu, (part, literal: string | undefined) => {
    if (literal !== undefined) return literal;
    if (part === 'yyyy') return pad(year, 4);
    return pad(part[0] === 'M' ? month : day, dateSystem === '1900' && serial === 60 ? 2 : part.length);
  });
}

export function temporalEntry(serial: number, code?: string, locale?: string, dateSystem: '1900' | '1904' = '1900'): string | undefined {
  const parts = temporalParts(code);
  if ((!parts.date && !parts.time) || serial < 0 || serial >= maxSerial || !Number.isFinite(serial)) return;
  const days = Math.floor(serial);
  let ticks = Math.round((serial - days) * tickDay);
  const ulp = serial === 0 ? 0 : 2 ** (Math.floor(Math.log2(serial)) - 52);
  const tolerance = Math.max(.5, ulp * tickDay * 2);
  for (let quantum = tickSecond; quantum >= 1; quantum /= 10) {
    const rounded = Math.round(ticks / quantum) * quantum;
    if (Math.abs(ticks - rounded) <= tolerance) { ticks = rounded; break; }
  }
  ticks = Math.min(ticks, tickDay - 1);
  const seconds = Math.floor(ticks / tickSecond);
  const clock = Math.floor(seconds / 3600) + ':' + pad(Math.floor(seconds / 60) % 60) + ':' + pad(seconds % 60) +
    (ticks % tickSecond ? '.' + pad(ticks % tickSecond, 7).replace(/0+$/u, '') : '');
  if (days === 0 && dateSystem !== '1904') return parts.time ? clock : undefined;
  const culture = explicitFormatLocale(code) ?? formatLocale(locale);
  return entryDate(days, culture.shortDate, dateSystem) + (parts.time || ticks ? ' ' + clock : '');
}

function parseClockWithFormat(text: string): { readonly serial: number; readonly format: string } | undefined {
  const match = /^(\d{1,2}):(\d{2})(?::(\d{2})([.,]\d{1,7})?)?(?:\s*([ap])m)?$/iu.exec(text);
  if (!match) return;
  const [, hour, minute, second, fraction, period] = match;
  const h = Number(hour), m = Number(minute), s = Number(second ?? 0);
  if (m > 59 || s > 59 || (period ? h < 1 || h > 12 : h > 23)) return;
  const hours = period ? h % 12 + (period.toLowerCase() === 'p' ? 12 : 0) : h;
  const serial = (hours * 3600 + m * 60 + s + Number(fraction?.replace(',', '.') ?? 0)) / 86_400;
  const format = second !== undefined
    ? (period ? 'h:mm:ss AM/PM' : 'h:mm:ss')
    : (period ? 'h:mm AM/PM' : 'h:mm');
  return { serial, format };
}

function parseClock(text: string): number | undefined {
  return parseClockWithFormat(text)?.serial;
}

const monthCandidatesCache = new Map<string, readonly { readonly month: number; readonly candidates: readonly string[] }[]>();

function monthNameCandidates(tag: string): readonly { readonly month: number; readonly candidates: readonly string[] }[] {
  const cached = monthCandidatesCache.get(tag);
  if (cached) return cached;
  const entries: { readonly month: number; readonly candidates: readonly string[] }[] = [];
  for (let month = 0; month < 12; month++) {
    const sample = new Date(Date.UTC(2000, month, 15));
    const unique = new Set<string>();
    for (const width of ['long', 'short'] as const) {
      const label = nameOf(sample, tag, 'month', width).toLocaleLowerCase(tag);
      const contextual = new Intl.DateTimeFormat(tag, { month: width, day: 'numeric', timeZone: 'UTC' })
        .formatToParts(sample).find(part => part.type === 'month')?.value.toLocaleLowerCase(tag);
      if (label) unique.add(label);
      if (contextual) unique.add(contextual);
    }
    entries.push({ month: month + 1, candidates: [...unique] });
  }
  monthCandidatesCache.set(tag, entries);
  return entries;
}

const romanMonths: Readonly<Record<string, number>> = {
  I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6,
  VII: 7, VIII: 8, IX: 9, X: 10, XI: 11, XII: 12,
};

/** Parses European/Czech Roman-numeral dates such as `08.IX.25`, `01.V.25`, or `18.XII.2025`. */
export function parseRomanDate(text: string): [number, number, number] | undefined {
  const match = /^(\d{1,2})[.\s/-]+([IVX]{1,4})[.\s/-]+(\d{2,4})$/iu.exec(text.trim());
  if (!match) return undefined;
  const month = romanMonths[match[2]!.toUpperCase()];
  if (!month) return undefined;
  const day = Number(match[1]);
  if (day < 1 || day > 31) return undefined;
  return [entryYear(match[3]!), month, day];
}

function matchMonthToken(token: string, tag: string): number | undefined {
  const normalized = token.toLocaleLowerCase(tag);
  const stripped = normalized.endsWith('.') ? normalized.slice(0, -1) : normalized;
  if (!stripped) return undefined;
  for (const { month, candidates } of monthNameCandidates(tag)) {
    for (const candidate of candidates) {
      const candidateStripped = candidate.endsWith('.') ? candidate.slice(0, -1) : candidate;
      if (normalized === candidate || stripped === candidate || stripped === candidateStripped) {
        return month;
      }
    }
  }
  return undefined;
}

function datePatternFormat(pattern: string): string {
  return pattern.replace(/"[^"]*"|M+/gu, match => match.startsWith('"') ? match : match.toLowerCase());
}

function parseDateWithFormat(
  text: string,
  pattern: string,
  tag: string,
  now?: Date,
): { readonly parts: [number, number, number]; readonly format: string } | undefined {
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/u.exec(text);
  if (iso) return { parts: [Number(iso[1]), Number(iso[2]), Number(iso[3])], format: 'yyyy-mm-dd' };
  const roman = parseRomanDate(text);
  if (roman) return { parts: roman, format: 'd-mmm-yy' };
  const order = [...pattern.replace(/"[^"]*"/gu, '').matchAll(/y+|M+|d+/gu)].map(match => match[0]![0]);
  const split = (input: string) => input.split(/[\s.,/-]+/u).filter(Boolean);
  const numericText = [...pattern.matchAll(/"([^"]*)"/gu)].reduce((value, match) => value.replace(match[1]!, ''), text).trim();
  if (!/\d/u.test(numericText)) return;

  // Named-month dates: exact token equality (never substring match).
  const tokens = split(numericText);
  if (tokens.some(token => !/^\d+$/u.test(token))) {
    let month: number | undefined;
    let monthIndex = -1;
    for (let i = 0; i < tokens.length; i++) {
      const matched = matchMonthToken(tokens[i]!, tag);
      if (matched !== undefined) {
        if (month !== undefined) return undefined;
        month = matched;
        monthIndex = i;
      }
    }
    if (month === undefined) return undefined;
    const nums = tokens.filter((_, i) => i !== monthIndex);
    if (nums.some(n => !/^\d+$/u.test(n))) return undefined;
    if (nums.length === 2) {
      const longYear = nums.findIndex(value => value.length === 4);
      const yearIndex = longYear >= 0 ? longYear : order[0] === 'y' ? 0 : 1;
      const yearText = nums[yearIndex]!;
      if (yearText.length > 4) return undefined;
      return { parts: [entryYear(yearText), month, Number(nums[1 - yearIndex])], format: 'd-mmm-yy' };
    }
    if (nums.length === 1) {
      const valueText = nums[0]!;
      if (valueText.length === 4) {
        const year = Number(valueText);
        if (year >= 1900 && year <= 9999) {
          return { parts: [year, month, 1], format: 'mmm-yy' };
        }
        return undefined;
      }
      if (valueText.length <= 2) {
        const day = Number(valueText);
        if (day >= 1 && day <= 31) {
          return { parts: [(now ?? new Date()).getFullYear(), month, day], format: 'd-mmm' };
        }
      }
    }
    return undefined;
  }

  // 3-part numeric date with uniform '/', '-', or '.' (when the locale pattern uses '.').
  const allowDot = pattern.replace(/"[^"]*"/gu, '').includes('.');
  const threePart = /^(\d{1,4})([/-]|\.)(\d{1,2})\2(\d{1,4})\s*\.?$/u.exec(numericText);
  if (threePart && (threePart[2] !== '.' || allowDot) && (!numericText.endsWith('.') || threePart[2] === '.')) {
    const fields = [threePart[1]!, threePart[3]!, threePart[4]!];
    const yearText = fields[order.indexOf('y')];
    if (!yearText || yearText.length > 4) return;
    return {
      parts: [entryYear(yearText), Number(fields[order.indexOf('M')]), Number(fields[order.indexOf('d')])],
      format: datePatternFormat(pattern),
    };
  }

  // 3-part numeric date with locale separators (e.g. "14. března" already handled; handle "dd. mm. yyyy").
  if (allowDot && tokens.length === 3 && tokens.every(t => /^\d+$/u.test(t)) && !numericText.includes(',') && !/\s/u.test(numericText.replace(/\.\s+/gu, '.'))) {
    const yearText = tokens[order.indexOf('y')];
    if (yearText && yearText.length <= 4) {
      return {
        parts: [entryYear(yearText), Number(tokens[order.indexOf('M')]), Number(tokens[order.indexOf('d')])],
        format: datePatternFormat(pattern),
      };
    }
  }

  // 2-part partial numeric date with '/' or '-' ONLY (never '.' or ',').
  const twoPart = /^(\d{1,2})([/-])(\d{1,2})$/u.exec(numericText);
  if (twoPart) {
    const first = Number(twoPart[1]);
    const second = Number(twoPart[3]);
    const currentYear = (now ?? new Date()).getFullYear();
    const dmy = order.indexOf('d') < order.indexOf('M');
    const month = dmy ? second : first;
    const day = dmy ? first : second;
    return { parts: [currentYear, month, day], format: 'd-mmm' };
  }

  return undefined;
}

function entryYear(text: string): number {
  const year = Number(text);
  return text.length <= 2 ? year + (year <= 49 ? 2000 : 1900) : year;
}

export function parseTemporalWithFormat(
  input: string,
  code?: string,
  locale?: string,
  now?: Date,
  dateSystem: '1900' | '1904' = '1900',
): { readonly serial: number; readonly inferredFormat: string } | undefined {
  const trimmed = input.trim();
  if (!trimmed) return undefined;
  const parts = temporalParts(code);
  const isGeneral = !code || /^general$/iu.test(code.trim());
  const romanFallback = !parts.date && !parts.time ? parseRomanDate(trimmed) : undefined;
  if (!parts.date && !parts.time && !isGeneral && !romanFallback) return undefined;
  const clock = !romanFallback ? parseClockWithFormat(trimmed) : undefined;
  if (clock !== undefined) return { serial: clock.serial, inferredFormat: clock.format };
  const match = /^(.+?)(?:[ T](\d{1,2}:\d{2}.*))?$/u.exec(trimmed);
  if (!match) return undefined;
  const culture = explicitFormatLocale(code) ?? formatLocale(locale);
  const timeResult = match[2] === undefined ? undefined : parseClockWithFormat(match[2]);
  if (match[2] !== undefined && timeResult === undefined) return undefined;
  const time = timeResult?.serial ?? 0;
  const dateText = match[1]!.replace(/\p{Cf}/gu, '').trim();
  if (dateSystem !== '1904' && /^(?:29[./-]0?2[./-]1900|0?2\/29\/1900)$/u.test(dateText)) {
    return {
      serial: 60 + time,
      inferredFormat: timeResult ? `${datePatternFormat(culture.shortDate)} ${timeResult.format}` : datePatternFormat(culture.shortDate),
    };
  }
  const dateResult = romanFallback
    ? { parts: romanFallback, format: 'd-mmm-yy' }
    : parseDateWithFormat(dateText, culture.shortDate, culture.tag, now);
  if (!dateResult) return undefined;
  const [year, month, day] = dateResult.parts;
  const minYear = dateSystem === '1904' ? 1904 : 1900;
  if (year < minYear || year > 9999 || month < 1 || month > 12 || day < 1 || day > 31) return undefined;
  const inferredFormat = timeResult ? `${dateResult.format} ${timeResult.format}` : dateResult.format;
  if (dateSystem !== '1904' && year === 1900 && month === 2 && day === 29) return { serial: 60 + time, inferredFormat };
  const stamp = Date.UTC(year, month - 1, day);
  if (new Date(stamp).getUTCMonth() !== month - 1) return undefined;
  const serial = dateSystem === '1904'
    ? (stamp - Date.UTC(1904, 0, 1)) / dayMs + time
    : (stamp - Date.UTC(1899, 11, 31)) / dayMs + (stamp >= Date.UTC(1900, 2, 1) ? 1 : 0) + time;
  return { serial, inferredFormat };
}

export function parseTemporalEntry(input: string, code?: string, locale?: string, dateSystem: '1900' | '1904' = '1900'): number | undefined {
  return parseTemporalWithFormat(input, code, locale, undefined, dateSystem)?.serial;
}
