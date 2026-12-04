import type { FormulaExpression } from '../../core/formula-references';
import { error, isError, isOmitted, type FormulaArray, type FormulaError, type Scalar } from '../formula-values';
import type { FunctionContext, FunctionSpec } from './types';

function scalar(args: readonly FormulaExpression[], index: number, ctx: FunctionContext): Scalar {
  return ctx.scalar(ctx.evaluate(args[index]!));
}

function integerArg(args: readonly FormulaExpression[], index: number, fallback: number, ctx: FunctionContext): number | FormulaError {
  const expression = args[index];
  if (!expression || isOmitted(ctx.evaluate(expression))) return fallback;
  const value = ctx.scalar(ctx.evaluate(expression));
  if (isError(value)) return value;
  const numeric = ctx.number(value);
  return Number.isFinite(numeric) ? Math.trunc(numeric) : error('#VALUE!');
}

function caseSensitive(args: readonly FormulaExpression[], index: number, ctx: FunctionContext): boolean | FormulaError {
  const mode = integerArg(args, index, 0, ctx);
  if (isError(mode)) return mode;
  return mode === 1 ? false : mode === 0 ? true : error('#VALUE!');
}

function compile(pattern: string, sensitive: boolean): RegExp | FormulaError {
  try {
    return new RegExp(pattern, sensitive ? 'gu' : 'giu');
  } catch {
    return error('#VALUE!');
  }
}

function expand(template: string, full: string, groups: Readonly<Record<string, string>> | undefined, captures: readonly (string | undefined)[]): string {
  let out = '';
  for (let index = 0; index < template.length; index++) {
    const char = template[index]!;
    if (char !== '$') { out += char; continue; }
    const next = template[index + 1];
    if (next === '$') { out += '$'; index++; continue; }
    if (next === '&') { out += full; index++; continue; }
    if (next === '{') {
      const close = template.indexOf('}', index + 2);
      if (close > 0) {
        out += groups?.[template.slice(index + 2, close)] ?? '';
        index = close;
        continue;
      }
    }
    let digits = '';
    let cursor = index + 1;
    while (cursor < template.length && digits.length < 2 && /\d/u.test(template[cursor]!)) digits += template[cursor++]!;
    if (!digits) { out += '$'; continue; }
    out += captures[Number(digits)] ?? '';
    index = cursor - 1;
  }
  return out;
}

export const regexFunctions: readonly FunctionSpec[] = [
  {
    name: 'REGEXTEST',
    category: 'text',
    minArgs: 2,
    maxArgs: 3,
    signature: [['text', 'pattern', '[case_sensitivity]']],
    evaluate(args, ctx) {
      if (args.length < 2 || args.length > 3) return error('#VALUE!');
      const text = scalar(args, 0, ctx);
      if (isError(text)) return text;
      const pattern = scalar(args, 1, ctx);
      if (isError(pattern)) return pattern;
      const sensitive = caseSensitive(args, 2, ctx);
      if (isError(sensitive)) return sensitive;
      const regex = compile(ctx.text(pattern), sensitive);
      if (isError(regex)) return regex;
      return regex.test(ctx.text(text));
    },
  },
  {
    name: 'REGEXEXTRACT',
    category: 'text',
    minArgs: 2,
    maxArgs: 4,
    signature: [['text', 'pattern', '[return_mode]', '[case_sensitivity]']],
    evaluate(args, ctx) {
      if (args.length < 2 || args.length > 4) return error('#VALUE!');
      const text = scalar(args, 0, ctx);
      if (isError(text)) return text;
      const pattern = scalar(args, 1, ctx);
      if (isError(pattern)) return pattern;
      const mode = integerArg(args, 2, 0, ctx);
      if (isError(mode)) return mode;
      if (![0, 1, 2].includes(mode)) return error('#VALUE!');
      const sensitive = caseSensitive(args, 3, ctx);
      if (isError(sensitive)) return sensitive;
      const regex = compile(ctx.text(pattern), sensitive);
      if (isError(regex)) return regex;
      const source = ctx.text(text);
      const matches = [...source.matchAll(regex)];
      if (!matches.length) return error('#N/A');
      if (mode === 0) return matches[0]![0];
      const values = mode === 1
        ? matches.map(match => match[0])
        : (matches[0]!.length > 1 ? matches[0]!.slice(1).map(group => group ?? '') : [matches[0]![0]]);
      const array: FormulaArray = {
        kind: 'array',
        rows: values.length,
        columns: 1,
        at: row => values[row] ?? '',
      };
      return array;
    },
  },
  {
    name: 'REGEXREPLACE',
    category: 'text',
    minArgs: 3,
    maxArgs: 5,
    signature: [['text', 'pattern', 'replacement', '[occurrence]', '[case_sensitivity]']],
    evaluate(args, ctx) {
      if (args.length < 3 || args.length > 5) return error('#VALUE!');
      const text = scalar(args, 0, ctx);
      if (isError(text)) return text;
      const pattern = scalar(args, 1, ctx);
      if (isError(pattern)) return pattern;
      const replacement = scalar(args, 2, ctx);
      if (isError(replacement)) return replacement;
      const occurrence = integerArg(args, 3, 0, ctx);
      if (isError(occurrence)) return occurrence;
      const sensitive = caseSensitive(args, 4, ctx);
      if (isError(sensitive)) return sensitive;
      const regex = compile(ctx.text(pattern), sensitive);
      if (isError(regex)) return regex;
      const source = ctx.text(text);
      const template = ctx.text(replacement);
      const matches = [...source.matchAll(regex)];
      const target = occurrence > 0 ? occurrence - 1 : occurrence < 0 ? matches.length + occurrence : -1;
      if (occurrence !== 0 && (target < 0 || target >= matches.length)) return source;
      let out = '';
      let cursor = 0;
      for (let index = 0; index < matches.length; index++) {
        const match = matches[index]!;
        if (index > cursor || match.index > cursor) out += source.slice(cursor, match.index);
        out += (occurrence === 0 || index === target)
          ? expand(template, match[0], match.groups, [match[0], ...match.slice(1)])
          : match[0];
        cursor = match.index + match[0].length;
        if (occurrence > 0 && index === target) break;
      }
      out += source.slice(cursor);
      return out;
    },
  },
];
