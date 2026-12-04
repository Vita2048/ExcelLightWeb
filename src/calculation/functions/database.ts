import type { FormulaExpression } from '../../core/formula-references';
import { error, isError, isOmitted, isRange, type FormulaError, type Range, type Scalar } from '../formula-values';
import { criteria } from './helpers';
import type { FunctionContext, FunctionSpec } from './types';

interface DatabaseView {
  readonly range: Range;
  readonly field: number;
  readonly criteria: readonly { readonly column: number; readonly test: (value: Scalar) => boolean }[][];
}

function singleRange(expression: FormulaExpression, ctx: FunctionContext): Range | FormulaError {
  const value = ctx.evaluate(expression, true);
  if (isError(value)) return value;
  if (!isRange(value) || value.length !== 1) return error('#VALUE!');
  return value[0]!;
}

function headerText(value: Scalar, ctx: FunctionContext): string {
  if (isError(value)) return '';
  return (value === null ? '' : ctx.text(value)).trim().toUpperCase();
}

function columnOfHeader(database: Range, label: string, ctx: FunctionContext): number {
  for (let column = database.left; column <= database.right; column++) {
    if (headerText(ctx.read(database, database.top, column), ctx) === label) return column;
  }
  return -1;
}

function databaseView(args: readonly FormulaExpression[], ctx: FunctionContext): DatabaseView | FormulaError {
  if (args.length !== 3) return error('#VALUE!');
  const database = singleRange(args[0]!, ctx);
  if (isError(database)) return database;
  const criteriaRange = singleRange(args[2]!, ctx);
  if (isError(criteriaRange)) return criteriaRange;
  if (database.bottom < database.top || criteriaRange.bottom < criteriaRange.top) return error('#VALUE!');
  if (criteriaRange.bottom === criteriaRange.top) return error('#VALUE!');

  const fieldInput = ctx.evaluate(args[1]!);
  if (isOmitted(fieldInput)) return { range: database, field: 0, criteria: criteriaRows(database, criteriaRange, ctx) };
  const fieldValue = ctx.scalar(fieldInput);
  if (isError(fieldValue)) return fieldValue;
  let field = -1;
  if (typeof fieldValue === 'number') {
    const index = Math.trunc(fieldValue);
    if (index >= 1 && index <= database.right - database.left + 1) field = database.left + index - 1;
  } else if (typeof fieldValue === 'string' || fieldValue === null) {
    field = columnOfHeader(database, headerText(fieldValue, ctx), ctx);
  }
  if (field < 0) return error('#VALUE!');

  return { range: database, field, criteria: criteriaRows(database, criteriaRange, ctx) };
}

function criteriaRows(database: Range, criteriaRange: Range, ctx: FunctionContext): { column: number; test: (value: Scalar) => boolean }[][] {
  const criteriaColumns: number[][] = [];
  for (let column = criteriaRange.left; column <= criteriaRange.right; column++) {
    const label = headerText(ctx.read(criteriaRange, criteriaRange.top, column), ctx);
    if (!label) continue;
    // A label the database does not have can never match a record.
    criteriaColumns.push([column, columnOfHeader(database, label, ctx)]);
  }
  const rows: { column: number; test: (value: Scalar) => boolean }[][] = [];
  for (let row = criteriaRange.top + 1; row <= criteriaRange.bottom; row++) {
    const tests: { column: number; test: (value: Scalar) => boolean }[] = [];
    for (const [criteriaColumn, target] of criteriaColumns) {
      const value = ctx.read(criteriaRange, row, criteriaColumn!);
      if (value === null || value === '') continue;
      if (isError(value)) {
        tests.push({ column: 0, test: () => false });
        continue;
      }
      tests.push(target! < 0
        ? { column: 0, test: () => false }
        : { column: target!, test: criteria(value, ctx.number) });
    }
    rows.push(tests);
  }
  return rows;
}

function matches(view: DatabaseView, row: number, ctx: FunctionContext): boolean {
  // A criteria row with no filled cells matches every record.
  return view.criteria.some(tests => tests.every(test =>
    test.column === 0 ? false : test.test(ctx.read(view.range, row, test.column))));
}

function selectedRows(view: DatabaseView, ctx: FunctionContext): number[] {
  const rows: number[] = [];
  for (let row = view.range.top + 1; row <= view.range.bottom; row++) {
    if (matches(view, row, ctx)) rows.push(row);
  }
  return rows;
}

function selected(view: DatabaseView, ctx: FunctionContext): Scalar[] {
  return selectedRows(view, ctx).map(row => view.field === 0 ? 1 : ctx.read(view.range, row, view.field));
}

function numbers(values: readonly Scalar[]): number[] {
  return values.filter((value): value is number => typeof value === 'number');
}

function variance(values: readonly number[], sample: boolean): number | undefined {
  const count = sample ? values.length - 1 : values.length;
  if (count < 1) return undefined;
  const mean = values.reduce((sum, value) => sum + value, 0) / values.length;
  return values.reduce((sum, value) => sum + (value - mean) ** 2, 0) / count;
}

function databaseSpec(
  name: string,
  minArgs: number,
  answer: (view: DatabaseView, ctx: FunctionContext) => Scalar,
  emptyField = false,
): FunctionSpec {
  return {
    name,
    category: 'statistical',
    minArgs,
    maxArgs: 3,
    signature: [['database', 'field', 'criteria']],
    evaluate(args, ctx): Scalar {
      if (args.length < minArgs || args.length > 3) return error('#VALUE!');
      const view = databaseView(args, ctx);
      if (isError(view)) return view;
      if (view.field === 0 && !emptyField) return error('#VALUE!');
      return answer(view, ctx);
    },
  };
}

function aggregate(name: string): FunctionSpec {
  return databaseSpec(name, 3, (view, ctx) => {
    const values = numbers(selected(view, ctx));
    if (!values.length) return name === 'DAVERAGE' ? error('#DIV/0!') : 0;
    if (name === 'DSUM') return values.reduce((sum, value) => sum + value, 0);
    if (name === 'DPRODUCT') return values.reduce((product, value) => product * value, 1);
    if (name === 'DAVERAGE') return values.reduce((sum, value) => sum + value, 0) / values.length;
    if (name === 'DMAX') return Math.max(...values);
    return Math.min(...values);
  });
}

export const databaseFunctions: readonly FunctionSpec[] = [
  aggregate('DAVERAGE'),
  databaseSpec('DCOUNT', 3, (view, ctx) => view.field === 0
    ? selectedRows(view, ctx).length
    : numbers(selected(view, ctx)).length, true),
  databaseSpec('DCOUNTA', 3, (view, ctx) => view.field === 0
    ? selectedRows(view, ctx).length
    : selected(view, ctx).filter(value => value !== null).length, true),
  databaseSpec('DGET', 3, (view, ctx) => {
    const values = selected(view, ctx);
    if (values.length === 0) return error('#VALUE!');
    if (values.length > 1) return error('#NUM!');
    return values[0]!;
  }),
  aggregate('DMAX'),
  aggregate('DMIN'),
  aggregate('DPRODUCT'),
  databaseSpec('DSTDEV', 3, (view, ctx) => {
    const result = variance(numbers(selected(view, ctx)), true);
    return result === undefined ? error('#DIV/0!') : Math.sqrt(result);
  }),
  databaseSpec('DSTDEVP', 3, (view, ctx) => {
    const result = variance(numbers(selected(view, ctx)), false);
    return result === undefined ? error('#DIV/0!') : Math.sqrt(result);
  }),
  aggregate('DSUM'),
  databaseSpec('DVAR', 3, (view, ctx) => {
    const result = variance(numbers(selected(view, ctx)), true);
    return result === undefined ? error('#DIV/0!') : result;
  }),
  databaseSpec('DVARP', 3, (view, ctx) => {
    const result = variance(numbers(selected(view, ctx)), false);
    return result === undefined ? error('#DIV/0!') : result;
  }),
];
