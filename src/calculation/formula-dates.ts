import { excelDateParts } from '../core/date-serial-probe';
import { error, finite, type Scalar } from './formula-values';

const dayMs = 86_400_000;
const epoch = Date.UTC(1899, 11, 31);
const march1900 = Date.UTC(1900, 2, 1);
const lastSerial = 2_958_465;
const offset1904 = 1462;
const lastSerial1904 = lastSerial - offset1904;

export function todaySerial(date: Date, dateSystem: '1900' | '1904' = '1900'): number {
  const midnight = Date.UTC(date.getFullYear(), date.getMonth(), date.getDate());
  const serial = (midnight - epoch) / dayMs + (midnight >= march1900 ? 1 : 0);
  return dateSystem === '1904' ? serial - offset1904 : serial;
}

export function nowSerial(date: Date, dateSystem: '1900' | '1904' = '1900'): number {
  const fraction = (date.getHours() * 3600 + date.getMinutes() * 60 + date.getSeconds() + date.getMilliseconds() / 1000) / 86_400;
  return todaySerial(date, dateSystem) + fraction;
}

export function dateToSerial(year: number, month: number, day: number, dateSystem: '1900' | '1904' = '1900'): number {
  const fullYear = year < 1900 ? year + 1900 : year;
  const stamp = Date.UTC(fullYear, month - 1, 1);
  const serial = (stamp - epoch) / dayMs + (stamp >= march1900 ? 1 : 0) + day - 1;
  return dateSystem === '1904' ? serial - offset1904 : serial;
}

export function parseTimeText(text: string): number {
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*(AM|PM)?$/iu.exec(text.trim());
  if (!m) return NaN;
  let hours = Number(m[1]);
  const minutes = Number(m[2]);
  const seconds = m[3] ? Number(m[3]) : 0;
  const mer = m[4]?.toUpperCase();
  if (minutes >= 60 || seconds >= 60) return NaN;
  if (mer) {
    if (hours < 1 || hours > 12) return NaN;
    if (mer === 'AM' && hours === 12) hours = 0;
    else if (mer === 'PM' && hours < 12) hours += 12;
  } else if (hours > 9999) {
    return NaN;
  }
  return ((hours * 3600 + minutes * 60 + seconds) / 86_400) % 1;
}

export function parseDateText(text: string, locale: string, dateSystem: '1900' | '1904' = '1900'): number {
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/u.exec(text.trim());
  let year: number, month: number, day: number;
  if (iso) {
    [, year, month, day] = iso.map(Number) as [number, number, number, number];
  } else {
    const options = { calendar: 'gregory', day: 'numeric', year: 'numeric' } as const;
    const sample = new Date(2001, 0, 23);
    let parts = new Intl.DateTimeFormat(locale, { ...options, month: 'numeric' }).formatToParts(sample);
    const separator = parts.find(part => part.type === 'literal')?.value.trim();
    let fields = separator ? text.trim().split(separator).map(field => field.trim()) : [];
    if (fields.length !== 3 || fields.some(field => !/^\d+$/u.test(field))) {
      const normalized = text.trim().toLocaleLowerCase(locale);
      search: for (const width of ['long', 'short'] as const) {
        const formatter = new Intl.DateTimeFormat(locale, { ...options, month: width });
        for (let month = 0; month < 12; month++) {
          const date = new Date(2001, month, 23);
          const sampleParts = formatter.formatToParts(date);
          const label = sampleParts.find(part => part.type === 'month')?.value.toLocaleLowerCase(locale);
          if (!label || !/\p{L}/u.test(label) || !normalized.includes(label)) continue;
          const candidate = normalized.replace(label, String(month + 1)).split(/[\s.,/-]+/u);
          if (candidate.length !== 3 || candidate.some(field => !/^\d+$/u.test(field))) continue;
          parts = sampleParts;
          fields = candidate;
          break search;
        }
      }
    }
    if (fields.length !== 3 || fields.some(field => !/^\d+$/u.test(field))) return NaN;
    const order = parts.filter(part => part.type === 'year' || part.type === 'month' || part.type === 'day');
    const values = new Map(order.map((part, index) => [part.type, Number(fields[index])]));
    year = values.get('year')!;
    if (fields[order.findIndex(part => part.type === 'year')]!.length <= 2) year += year <= 49 ? 2000 : 1900;
    month = values.get('month')!;
    day = values.get('day')!;
  }
  const minYear = dateSystem === '1904' ? 1904 : 1900;
  if (year < minYear || year > 9999 || month < 1 || month > 12 || day < 1 || day > 31) return NaN;
  const stamp = Date.UTC(year, month - 1, day);
  if (new Date(stamp).getUTCMonth() !== month - 1) return NaN;
  const serial = (stamp - epoch) / dayMs + (stamp >= march1900 ? 1 : 0);
  return dateSystem === '1904' ? serial - offset1904 : serial;
}

export function dateFunction(name: string, args: readonly Scalar[], today: number,
  number: (value: Scalar) => number, locale: string, dateSystem: '1900' | '1904' = '1900'): Scalar {
  if (name === 'TODAY') return args.length === 0 ? finite(today) : error('#VALUE!');
  const expected = name === 'DATE' ? 3 : 1;
  if (args.length !== expected) return error('#VALUE!');
  const numbers = args.map(value => {
    const numeric = number(value);
    return name !== 'DATE' && typeof value === 'string' && Number.isNaN(numeric) ? parseDateText(value, locale, dateSystem) : numeric;
  });
  if (numbers.some(Number.isNaN)) return error('#VALUE!');
  if (numbers.some(value => !Number.isFinite(value))) return error('#NUM!');
  const maxSerial = dateSystem === '1904' ? lastSerial1904 : lastSerial;
  if (name === 'DATE') {
    const [year, month, day] = numbers.map(Math.trunc) as [number, number, number];
    if (year < 0 || year > 9999) return error('#NUM!');
    const fullYear = year < 1900 ? year + 1900 : year;
    const stamp = Date.UTC(fullYear, month - 1, 1);
    const serial1900 = (stamp - epoch) / dayMs + (stamp >= march1900 ? 1 : 0) + day - 1;
    const serial = dateSystem === '1904' ? serial1900 - offset1904 : serial1900;
    return Number.isFinite(serial) && serial >= 0 && serial <= maxSerial ? serial : error('#NUM!');
  }
  const serial = numbers[0]!;
  if (serial < 0 || serial >= maxSerial + 1) return error('#NUM!');
  const parts = dateSystem === '1904'
    ? excelDateParts(serial, 1904)
    : serial < 1 ? [1900, 1, 0] : excelDateParts(serial);
  return parts[name === 'YEAR' ? 0 : name === 'MONTH' ? 1 : 2]!;
}
