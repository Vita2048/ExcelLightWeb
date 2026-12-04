import type { FormulaExpression } from '../../core/formula-references';
import { error, isError, isOmitted, isRange, type FormulaError, type Scalar } from '../formula-values';
import { searchWildcard } from './text';
import type { FunctionContext, FunctionSpec } from './types';

const singleText: readonly [readonly string[]] = [['text']];

function arg(args: readonly FormulaExpression[], index: number, ctx: FunctionContext): Scalar {
  return ctx.scalar(ctx.evaluate(args[index]!));
}

function integerArg(args: readonly FormulaExpression[], index: number, fallback: number, ctx: FunctionContext): number | FormulaError {
  const expression = args[index];
  if (!expression || isOmitted(ctx.evaluate(expression))) return fallback;
  const value = ctx.scalar(ctx.evaluate(expression));
  if (isError(value)) return value;
  return Math.trunc(ctx.number(value));
}

// The local Excel build has no East Asian language pack, so its byte functions count
// characters. ExcelLight implements the documented DBCS byte behaviour instead.
function isDoubleByte(codePoint: number): boolean {
  return (codePoint >= 0x1100 && codePoint <= 0x115f)
    || codePoint === 0x2329 || codePoint === 0x232a
    || (codePoint >= 0x2e80 && codePoint <= 0x303e)
    || (codePoint >= 0x3041 && codePoint <= 0x33ff)
    || (codePoint >= 0x3400 && codePoint <= 0x4dbf)
    || (codePoint >= 0x4e00 && codePoint <= 0x9fff)
    || (codePoint >= 0xa000 && codePoint <= 0xa4cf)
    || (codePoint >= 0xac00 && codePoint <= 0xd7a3)
    || (codePoint >= 0xf900 && codePoint <= 0xfaff)
    || (codePoint >= 0xfe10 && codePoint <= 0xfe19)
    || (codePoint >= 0xfe30 && codePoint <= 0xfe6f)
    || (codePoint >= 0xff00 && codePoint <= 0xff60)
    || (codePoint >= 0xffe0 && codePoint <= 0xffe6)
    || (codePoint >= 0x20000 && codePoint <= 0x3fffd);
}

function width(char: string): number {
  return isDoubleByte(char.codePointAt(0)!) ? 2 : 1;
}

function byteLength(text: string): number {
  let total = 0;
  for (const char of text) total += width(char);
  return total;
}

function edgeByBytes(text: string, size: number, fromEnd: boolean): string {
  const chars = [...text];
  let total = 0;
  if (!fromEnd) {
    let out = '';
    for (const char of chars) {
      const next = width(char);
      if (total + next > size) break;
      out += char;
      total += next;
    }
    return out;
  }
  let out = '';
  for (let i = chars.length - 1; i >= 0; i--) {
    const next = width(chars[i]!);
    if (total + next > size) break;
    out = chars[i]! + out;
    total += next;
  }
  return out;
}

function middleByBytes(text: string, start: number, size: number): string {
  const limit = start + size - 1;
  let position = 1;
  let out = '';
  for (const char of text) {
    const end = position + width(char) - 1;
    if (end >= start && position <= limit) out += char;
    position = end + 1;
    if (position > limit) break;
  }
  return out;
}

function replaceByBytes(text: string, start: number, size: number, replacement: string): string {
  let position = 1;
  let from = -1;
  let to = text.length;
  for (let index = 0; index < text.length; index++) {
    const char = String.fromCodePoint(text.codePointAt(index)!);
    const end = position + width(char) - 1;
    if (from < 0 && end >= start) from = index;
    if (end >= start + size - 1) { to = index + char.length; break; }
    position = end + 1;
    index += char.length - 1;
  }
  if (from < 0) return start === byteLength(text) + 1 && size === 0 ? text + replacement : text;
  return text.slice(0, from) + replacement + text.slice(to);
}

function bytePosition(text: string, charIndex: number): number {
  return byteLength([...text].slice(0, charIndex).join(''));
}

function charIndexAtByte(text: string, byte: number): number {
  let position = 1;
  const chars = [...text];
  for (let index = 0; index < chars.length; index++) {
    const end = position + width(chars[index]!) - 1;
    if (byte <= end) return index;
    position = end + 1;
  }
  return chars.length;
}

function byteFind(find: string, within: string, start: number, wildcardMatch: boolean): Scalar {
  if (find === '') return start;
  const charStart = charIndexAtByte(within, start);
  if (wildcardMatch) {
    const hit = searchWildcard(find, within, charStart);
    return hit < 0 ? error('#VALUE!') : bytePosition(within, hit - 1) + 1;
  }
  const index = within.indexOf(find, charStart);
  return index < 0 ? error('#VALUE!') : bytePosition(within, index) + 1;
}

const halfToFullKatakana: Readonly<Record<string, string>> = {
  '｡': '。', '｢': '「', '｣': '」', '､': '、', '･': '・', 'ｦ': 'ヲ', 'ｧ': 'ァ', 'ｨ': 'ィ',
  'ｩ': 'ゥ', 'ｪ': 'ェ', 'ｫ': 'ォ', 'ｬ': 'ャ', 'ｭ': 'ュ', 'ｮ': 'ョ', 'ｯ': 'ッ', 'ｰ': 'ー',
  'ｱ': 'ア', 'ｲ': 'イ', 'ｳ': 'ウ', 'ｴ': 'エ', 'ｵ': 'オ', 'ｶ': 'カ', 'ｷ': 'キ', 'ｸ': 'ク',
  'ｹ': 'ケ', 'ｺ': 'コ', 'ｻ': 'サ', 'ｼ': 'シ', 'ｽ': 'ス', 'ｾ': 'セ', 'ｿ': 'ソ', 'ﾀ': 'タ',
  'ﾁ': 'チ', 'ﾂ': 'ツ', 'ﾃ': 'テ', 'ﾄ': 'ト', 'ﾅ': 'ナ', 'ﾆ': 'ニ', 'ﾇ': 'ヌ', 'ﾈ': 'ネ',
  'ﾉ': 'ノ', 'ﾊ': 'ハ', 'ﾋ': 'ヒ', 'ﾌ': 'フ', 'ﾍ': 'ヘ', 'ﾎ': 'ホ', 'ﾏ': 'マ', 'ﾐ': 'ミ',
  'ﾑ': 'ム', 'ﾒ': 'メ', 'ﾓ': 'モ', 'ﾔ': 'ヤ', 'ﾕ': 'ユ', 'ﾖ': 'ヨ', 'ﾗ': 'ラ', 'ﾘ': 'リ',
  'ﾙ': 'ル', 'ﾚ': 'レ', 'ﾛ': 'ロ', 'ﾜ': 'ワ', 'ﾝ': 'ン', 'ﾞ': '゛', 'ﾟ': '゜',
};
const voicedKatakana: Readonly<Record<string, string>> = {
  'ウ゛': 'ヴ', 'カ゛': 'ガ', 'キ゛': 'ギ', 'ク゛': 'グ', 'ケ゛': 'ゲ', 'コ゛': 'ゴ',
  'サ゛': 'ザ', 'シ゛': 'ジ', 'ス゛': 'ズ', 'セ゛': 'ゼ', 'ソ゛': 'ゾ',
  'タ゛': 'ダ', 'チ゛': 'ヂ', 'ツ゛': 'ヅ', 'テ゛': 'デ', 'ト゛': 'ド',
  'ハ゛': 'バ', 'ヒ゛': 'ビ', 'フ゛': 'ブ', 'ヘ゛': 'ベ', 'ホ゛': 'ボ',
  'ハ゜': 'パ', 'ヒ゜': 'ピ', 'フ゜': 'プ', 'ヘ゜': 'ペ', 'ホ゜': 'ポ',
};
const fullToHalfKatakana: Readonly<Record<string, string>> = (() => {
  const map: Record<string, string> = {};
  for (const [half, full] of Object.entries(halfToFullKatakana)) map[full] = half;
  for (const [composed, pair] of Object.entries(voicedKatakana)) {
    const base = map[pair.slice(0, 1)] ?? pair.slice(0, 1);
    map[composed] = base + (pair.slice(1) === '゛' ? 'ﾞ' : 'ﾟ');
  }
  return map;
})();

function toFullWidth(text: string): string {
  let out = '';
  for (const char of text) {
    const code = char.codePointAt(0)!;
    if (code === 0x20) out += '\u3000';
    else if (code >= 0x21 && code <= 0x7e) out += String.fromCodePoint(code + 0xfee0);
    else out += halfToFullKatakana[char] ?? char;
  }
  return out.replace(/([ウカキクケコサシスセソタチツテトハヒフヘホ])゛/gu, (_, base: string) =>
    voicedKatakana[base + '゛'] ?? base + '゛')
    .replace(/([ハヒフヘホ])゜/gu, (_, base: string) => voicedKatakana[base + '゜'] ?? base + '゜');
}

function toHalfWidth(text: string): string {
  let out = '';
  for (const char of text) {
    const code = char.codePointAt(0)!;
    if (code === 0x3000) out += ' ';
    else if (code >= 0xff01 && code <= 0xff5e) out += String.fromCodePoint(code - 0xfee0);
    else out += fullToHalfKatakana[char] ?? char;
  }
  return out;
}

const thaiDigits = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];

function thaiBelowMillion(value: number, higher: boolean): string {
  let out = '';
  const hundredThousands = Math.floor(value / 100000) % 10;
  const tenThousands = Math.floor(value / 10000) % 10;
  const thousands = Math.floor(value / 1000) % 10;
  const hundreds = Math.floor(value / 100) % 10;
  const tens = Math.floor(value / 10) % 10;
  const units = value % 10;
  if (hundredThousands) out += thaiDigits[hundredThousands]! + 'แสน';
  if (tenThousands) out += thaiDigits[tenThousands]! + 'หมื่น';
  if (thousands) out += thaiDigits[thousands]! + 'พัน';
  if (hundreds) out += thaiDigits[hundreds]! + 'ร้อย';
  if (tens === 1) out += 'สิบ';
  else if (tens === 2) out += 'ยี่สิบ';
  else if (tens > 2) out += thaiDigits[tens]! + 'สิบ';
  if (units) out += units === 1 && (higher || value > 1) ? 'เอ็ด' : thaiDigits[units]!;
  return out;
}

function thaiNumber(value: number): string {
  if (value < 1000000) return thaiBelowMillion(value, false);
  const high = Math.floor(value / 1000000);
  const low = value % 1000000;
  return thaiNumber(high) + 'ล้าน' + (low ? thaiBelowMillion(low, true) : '');
}

function bahtText(value: number): Scalar {
  if (!Number.isFinite(value)) return error('#NUM!');
  const satang = Math.round(Math.abs(value) * 100);
  const baht = Math.floor(satang / 100);
  const remainder = satang % 100;
  const prefix = value < 0 ? 'ลบ' : '';
  const whole = baht === 0 ? thaiDigits[0]! : thaiNumber(baht);
  return prefix + whole + 'บาท' + (remainder ? thaiNumber(remainder) + 'สตางค์' : 'ถ้วน');
}

function encodeUrl(text: string): Scalar {
  try {
    return encodeURIComponent(text).replace(/[!'()*~]/gu,
      char => '%' + char.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0'));
  } catch {
    return error('#VALUE!');
  }
}

function byteEdge(name: 'LEFTB' | 'RIGHTB'): FunctionSpec {
  return {
    name,
    category: 'text',
    minArgs: 1,
    maxArgs: 2,
    signature: [['text', '[num_bytes]']],
    evaluate(args, ctx) {
      if (args.length < 1 || args.length > 2) return error('#VALUE!');
      const value = arg(args, 0, ctx);
      if (isError(value)) return value;
      const size = integerArg(args, 1, 1, ctx);
      if (isError(size)) return size;
      if (size < 0) return error('#VALUE!');
      return edgeByBytes(ctx.text(value), size, name === 'RIGHTB');
    },
  };
}

export const extendedTextFunctions: readonly FunctionSpec[] = [
  {
    name: 'LENB',
    category: 'text',
    minArgs: 1,
    maxArgs: 1,
    signature: singleText,
    evaluate(args, ctx) {
      if (args.length !== 1) return error('#VALUE!');
      const value = arg(args, 0, ctx);
      return isError(value) ? value : byteLength(ctx.text(value));
    },
  },
  byteEdge('LEFTB'),
  byteEdge('RIGHTB'),
  {
    name: 'MIDB',
    category: 'text',
    minArgs: 3,
    maxArgs: 3,
    signature: [['text', 'start_num', 'num_bytes']],
    evaluate(args, ctx) {
      if (args.length !== 3) return error('#VALUE!');
      const value = arg(args, 0, ctx);
      if (isError(value)) return value;
      const start = integerArg(args, 1, 1, ctx);
      if (isError(start)) return start;
      const size = integerArg(args, 2, 0, ctx);
      if (isError(size)) return size;
      if (start < 1 || size < 0) return error('#VALUE!');
      return middleByBytes(ctx.text(value), start, size);
    },
  },
  {
    name: 'FINDB',
    category: 'text',
    minArgs: 2,
    maxArgs: 3,
    signature: [['find_text', 'within_text', '[start_num]']],
    evaluate(args, ctx) {
      if (args.length < 2 || args.length > 3) return error('#VALUE!');
      const find = arg(args, 0, ctx);
      if (isError(find)) return find;
      const within = arg(args, 1, ctx);
      if (isError(within)) return within;
      const start = integerArg(args, 2, 1, ctx);
      if (isError(start)) return start;
      const haystack = ctx.text(within);
      if (start < 1 || start > byteLength(haystack)) return error('#VALUE!');
      return byteFind(ctx.text(find), haystack, start, false);
    },
  },
  {
    name: 'SEARCHB',
    category: 'text',
    minArgs: 2,
    maxArgs: 3,
    signature: [['find_text', 'within_text', '[start_num]']],
    evaluate(args, ctx) {
      if (args.length < 2 || args.length > 3) return error('#VALUE!');
      const find = arg(args, 0, ctx);
      if (isError(find)) return find;
      const within = arg(args, 1, ctx);
      if (isError(within)) return within;
      const start = integerArg(args, 2, 1, ctx);
      if (isError(start)) return start;
      const haystack = ctx.text(within);
      if (start < 1 || start > byteLength(haystack)) return error('#VALUE!');
      return byteFind(ctx.text(find), haystack, start, true);
    },
  },
  {
    name: 'REPLACEB',
    category: 'text',
    minArgs: 4,
    maxArgs: 4,
    signature: [['old_text', 'start_num', 'num_bytes', 'new_text']],
    evaluate(args, ctx) {
      if (args.length !== 4) return error('#VALUE!');
      const oldText = arg(args, 0, ctx);
      if (isError(oldText)) return oldText;
      const start = integerArg(args, 1, 1, ctx);
      if (isError(start)) return start;
      const size = integerArg(args, 2, 0, ctx);
      if (isError(size)) return size;
      const newText = arg(args, 3, ctx);
      if (isError(newText)) return newText;
      if (start < 1 || size < 0) return error('#VALUE!');
      return replaceByBytes(ctx.text(oldText), start, size, ctx.text(newText));
    },
  },
  {
    name: 'ENCODEURL',
    category: 'text',
    minArgs: 1,
    maxArgs: 1,
    signature: singleText,
    evaluate(args, ctx) {
      if (args.length !== 1) return error('#VALUE!');
      const value = arg(args, 0, ctx);
      return isError(value) ? value : encodeUrl(ctx.text(value));
    },
  },
  {
    name: 'BAHTTEXT',
    category: 'text',
    minArgs: 1,
    maxArgs: 1,
    signature: [['number']],
    evaluate(args, ctx) {
      if (args.length !== 1) return error('#VALUE!');
      const value = arg(args, 0, ctx);
      if (isError(value)) return value;
      const numeric = ctx.number(value);
      return Number.isFinite(numeric) ? bahtText(numeric) : error('#VALUE!');
    },
  },
  {
    name: 'ASC',
    category: 'text',
    minArgs: 1,
    maxArgs: 1,
    signature: singleText,
    evaluate(args, ctx) {
      if (args.length !== 1) return error('#VALUE!');
      const value = arg(args, 0, ctx);
      return isError(value) ? value : toHalfWidth(ctx.text(value));
    },
  },
  {
    name: 'DBCS',
    category: 'text',
    minArgs: 1,
    maxArgs: 1,
    signature: singleText,
    evaluate(args, ctx) {
      if (args.length !== 1) return error('#VALUE!');
      const value = arg(args, 0, ctx);
      return isError(value) ? value : toFullWidth(ctx.text(value));
    },
  },
  {
    name: 'JIS',
    category: 'text',
    minArgs: 1,
    maxArgs: 1,
    signature: singleText,
    evaluate(args, ctx) {
      if (args.length !== 1) return error('#VALUE!');
      const value = arg(args, 0, ctx);
      return isError(value) ? value : toFullWidth(ctx.text(value));
    },
  },
  {
    name: 'PHONETIC',
    category: 'text',
    minArgs: 1,
    maxArgs: 1,
    signature: [['reference']],
    evaluate(args, ctx) {
      if (args.length !== 1) return error('#VALUE!');
      const value = ctx.evaluate(args[0]!, true);
      if (isError(value)) return value;
      if (!isRange(value) || value.length !== 1) return error('#VALUE!');
      const area = value[0]!;
      if (area.top !== area.bottom || area.left !== area.right) return error('#VALUE!');
      // Phonetic runs from imported xlsx files are not preserved by the workbook model.
      return error('#N/A');
    },
  },
];
