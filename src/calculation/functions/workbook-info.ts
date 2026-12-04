import type { FormulaExpression } from '../../core/formula-references';
import type { CellStyle } from '../../core/workbook';
import { error, isError, isRange, type FormulaArray, type FormulaError, type Range, type Scalar } from '../formula-values';
import type { FunctionContext, FunctionSpec } from './types';

function reference(args: readonly FormulaExpression[], ctx: FunctionContext): Range | FormulaError | undefined {
  const expression = args[1];
  if (!expression) return undefined;
  const value = ctx.evaluate(expression, true);
  if (isError(value)) return value;
  if (!isRange(value) || value.length === 0) return error('#VALUE!');
  return value[0]!;
}

function sheetNamePrefix(name: string, current: string | undefined): string {
  if (name === current) return '';
  return /^[A-Za-z_][A-Za-z0-9_.]*$/u.test(name) ? `${name}!` : `'${name.replaceAll("'", "''")}'!`;
}

function formatCode(style: CellStyle | undefined): string {
  const format = style?.numberFormat;
  if (!format || /^general$/iu.test(format)) return 'G';
  const lower = format.toLowerCase();
  if (lower.includes('%')) return `P${(format.split('.')[1] ?? '').replace(/[^0#]/gu, '').length}`;
  if (/[ymd]/u.test(lower) && !/[hs]/u.test(lower)) {
    const part = lower.includes('yyyy') ? 4 : lower.includes('yy') ? 2 : 1;
    return `D${part}`;
  }
  if (/[hs]/u.test(lower)) return 'D9';
  if (/e[+-]/u.test(lower)) return `S${(format.split('.')[1] ?? '').replace(/[^0#]/gu, '').length}`;
  const decimals = (format.split('.')[1] ?? '').replace(/[^0#]/gu, '').length;
  if (/[$€£¥]/u.test(format)) return `C${decimals}`;
  if (format.includes(',')) return `,${decimals}`;
  return `F${decimals}`;
}

function prefixOf(style: CellStyle | undefined, value: Scalar): string {
  const alignment = style?.alignment?.toLowerCase();
  if (alignment?.includes('left') || alignment?.includes('justify')) return "'";
  if (alignment?.includes('right')) return '"';
  if (alignment?.includes('center')) return '^';
  if (alignment?.includes('fill')) return '\\';
  if (alignment) return '';
  if (typeof value === 'string') return "'";
  if (typeof value === 'number') return '"';
  return '';
}

function cellSpec(name: 'CELL'): FunctionSpec {
  return {
    name,
    category: 'info',
    minArgs: 1,
    maxArgs: 2,
    signature: [['info_type', '[reference]']],
    evaluate(args, ctx) {
      if (args.length < 1 || args.length > 2) return error('#VALUE!');
      const infoType = ctx.scalar(ctx.evaluate(args[0]!));
      if (isError(infoType)) return infoType;
      const area = reference(args, ctx);
      if (isError(area)) return area;
      const target = area ?? { sheetId: ctx.target.sheetId, top: ctx.target.row, left: ctx.target.column, bottom: ctx.target.row, right: ctx.target.column };
      const row = area ? area.top : ctx.target.row;
      const column = area ? area.left : ctx.target.column;
      const value = ctx.read(target, row, column);
      const cell = ctx.cellAt(target.sheetId, row, column);
      const sheet = ctx.sheets.find(entry => entry.id === target.sheetId);
      const kind = String(ctx.text(infoType)).toLowerCase();
      switch (kind) {
        case 'address': {
          const prefix = sheet ? sheetNamePrefix(sheet.name, ctx.sheets.find(entry => entry.id === ctx.target.sheetId)?.name) : '';
          return `${prefix}$${columnLabel(column)}$${row}`;
        }
        case 'col': return column;
        case 'row': return row;
        case 'contents': return value === null ? 0 : value;
        case 'type':
          if (value === null) return 'b';
          return typeof value === 'string' ? 'l' : 'v';
        case 'prefix': return prefixOf(cell?.style, value);
        case 'protect': return 1;
        case 'format': return formatCode(cell?.style);
        case 'color': return 0;
        case 'parentheses': return 0;
        case 'width': {
          const custom = ctx.columnWidth(target.sheetId, column);
          const width = custom === undefined ? 8 : Math.round(custom);
          const array: FormulaArray = {
            kind: 'array',
            rows: 1,
            columns: 2,
            at: (_, index) => index === 0 ? width : custom === undefined,
          };
          return array;
        }
        // Browser workbooks are never saved to a filesystem path.
        case 'filename': return '';
        default: return error('#VALUE!');
      }
    },
  };
}

function columnLabel(column: number): string {
  let label = '';
  for (let value = column; value > 0; value = Math.floor((value - 1) / 26)) {
    label = String.fromCharCode(65 + ((value - 1) % 26)) + label;
  }
  return label;
}

const infoValues: Readonly<Record<string, Scalar>> = {
  directory: '',
  numfile: 1,
  recalc: 'Automatic',
  release: '16.0',
  system: 'pcdos',
  osversion: 'Web',
  memavail: error('#N/A'),
  memused: error('#N/A'),
  totmem: error('#N/A'),
};

function sheetsArg(args: readonly FormulaExpression[], ctx: FunctionContext): readonly Range[] | string | FormulaError | undefined {
  const expression = args[0];
  if (!expression) return undefined;
  const value = ctx.evaluate(expression, true);
  if (isError(value)) return value;
  if (isRange(value)) return value;
  const resolved = ctx.scalar(value);
  if (isError(resolved)) return resolved;
  if (typeof resolved !== 'string') return error('#VALUE!');
  return resolved;
}

function matchingSheet(name: string, ctx: FunctionContext): { id: string; name: string } | undefined {
  const key = name.toLowerCase();
  return ctx.sheets.find(entry => entry.name.toLowerCase() === key);
}

function sheetNumber(area: readonly Range[], ctx: FunctionContext): number | FormulaError {
  const ids = [...new Set(area.map(entry => entry.sheetId))];
  if (ids.length !== 1) return error('#VALUE!');
  const index = ctx.sheets.findIndex(entry => entry.id === ids[0]);
  return index < 0 ? error('#REF!') : index + 1;
}

export const workbookInfoFunctions: readonly FunctionSpec[] = [
  cellSpec('CELL'),
  {
    name: 'INFO',
    category: 'info',
    minArgs: 1,
    maxArgs: 1,
    signature: [['info_type']],
    evaluate(args, ctx) {
      if (args.length !== 1) return error('#VALUE!');
      const value = ctx.scalar(ctx.evaluate(args[0]!));
      if (isError(value)) return value;
      return infoValues[ctx.text(value).toLowerCase()] ?? error('#VALUE!');
    },
  },
  {
    name: 'SHEET',
    category: 'info',
    minArgs: 0,
    maxArgs: 1,
    signature: [['[value]']],
    evaluate(args, ctx) {
      if (args.length > 1) return error('#VALUE!');
      const input = sheetsArg(args, ctx);
      if (isError(input)) return input;
      if (input === undefined) {
        const index = ctx.sheets.findIndex(entry => entry.id === ctx.target.sheetId);
        return index < 0 ? error('#REF!') : index + 1;
      }
      if (typeof input === 'string') {
        const sheet = matchingSheet(input.trim(), ctx);
        return sheet ? ctx.sheets.indexOf(sheet) + 1 : error('#N/A');
      }
      return sheetNumber(input, ctx);
    },
  },
  {
    name: 'SHEETS',
    category: 'info',
    minArgs: 0,
    maxArgs: 1,
    signature: [['[value]']],
    evaluate(args, ctx) {
      if (args.length > 1) return error('#VALUE!');
      const input = sheetsArg(args, ctx);
      if (isError(input)) return input;
      if (input === undefined) return ctx.sheets.length;
      if (typeof input === 'string') return matchingSheet(input.trim(), ctx) ? 1 : error('#N/A');
      const ids = new Set(input.map(entry => entry.sheetId));
      return ids.size;
    },
  },
];
