import type { FormulaExpression } from '../../core/formula-references';
import {
  arrayFromMatrix, arrayValues, error, finite, isArray, isError, isOmitted, isRange,
  type FormulaError, type Scalar,
} from '../formula-values';
import { chi2Cdf, fCdf, normSCdf, normSInv, studentCdf } from './distributions';
import { collectNumbers } from './helpers';
import type { FunctionContext, FunctionSpec } from './types';

function spec(name: string, parameters: readonly string[], minArgs: number, evaluate: FunctionSpec['evaluate'], variadic = false): FunctionSpec {
  return {
    name,
    category: 'statistical',
    minArgs,
    maxArgs: variadic ? 255 : parameters.length,
    signature: variadic ? [parameters, true] : [parameters],
    evaluate,
  };
}

function num(expr: FormulaExpression, ctx: FunctionContext): number | FormulaError {
  const value = ctx.evaluate(expr);
  if (isOmitted(value)) return 0;
  const scalar = ctx.scalar(value);
  if (isError(scalar)) return scalar;
  const parsed = ctx.number(scalar);
  return Number.isFinite(parsed) ? parsed : error('#VALUE!');
}

function optionalNum(args: readonly FormulaExpression[], index: number, ctx: FunctionContext, fallback: number): number | FormulaError {
  if (index >= args.length) return fallback;
  const value = ctx.evaluate(args[index]!);
  if (isOmitted(value)) return fallback;
  const scalar = ctx.scalar(value);
  if (isError(scalar)) return scalar;
  const parsed = ctx.number(scalar);
  return Number.isFinite(parsed) ? parsed : error('#VALUE!');
}

function flag(expr: FormulaExpression, ctx: FunctionContext, fallback: boolean): boolean | FormulaError {
  const value = ctx.evaluate(expr);
  if (isOmitted(value)) return fallback;
  const scalar = ctx.scalar(value);
  if (isError(scalar)) return scalar;
  if (typeof scalar === 'boolean') return scalar;
  if (typeof scalar === 'string' && /^(?:TRUE|FALSE)$/iu.test(scalar.trim())) return scalar.trim().toUpperCase() === 'TRUE';
  const parsed = ctx.number(scalar);
  return Number.isFinite(parsed) ? parsed !== 0 : error('#VALUE!');
}

function out(value: number): Scalar {
  return Number.isFinite(value) ? finite(value) : error('#NUM!');
}

function meanOf(values: readonly number[]): number {
  let sum = 0;
  for (const value of values) sum += value;
  return sum / values.length;
}

function sampleVariance(values: readonly number[]): number {
  const n = values.length;
  if (n < 2) return Number.NaN;
  const mean = meanOf(values);
  let sum = 0;
  for (const value of values) {
    const delta = value - mean;
    sum += delta * delta;
  }
  return sum / (n - 1);
}

function populationVariance(values: readonly number[]): number {
  const n = values.length;
  if (n < 1) return Number.NaN;
  const mean = meanOf(values);
  let sum = 0;
  for (const value of values) {
    const delta = value - mean;
    sum += delta * delta;
  }
  return sum / n;
}

function collectFlat(expr: FormulaExpression, ctx: FunctionContext): Scalar[] | FormulaError {
  const value = ctx.evaluate(expr, true);
  if (isError(value)) return value;
  if (isOmitted(value)) return error('#VALUE!');
  const items: Scalar[] = [];
  if (isRange(value)) {
    if (value.length !== 1) return error('#VALUE!');
    for (const item of ctx.values(value[0]!)) items.push(item);
    return items;
  }
  if (isArray(value)) {
    for (const item of arrayValues(value)) items.push(item);
    return items;
  }
  return [ctx.scalar(value)];
}

function numbersFrom(items: readonly Scalar[]): number[] | FormulaError {
  const numbers: number[] = [];
  for (const item of items) {
    if (isError(item)) return item;
    if (typeof item === 'number') numbers.push(item);
  }
  return numbers;
}

function collectOne(expr: FormulaExpression, ctx: FunctionContext): number[] | FormulaError {
  const items = collectFlat(expr, ctx);
  return isError(items) ? items : numbersFrom(items);
}

function collectMany(args: readonly FormulaExpression[], ctx: FunctionContext): number[] | FormulaError {
  const numbers: number[] = [];
  for (const arg of args) {
    const part = collectOne(arg, ctx);
    if (isError(part)) return part;
    numbers.push(...part);
  }
  return numbers;
}

function collectAdjusted(args: readonly FormulaExpression[], ctx: FunctionContext): number[] | FormulaError {
  const numbers: number[] = [];
  const push = (item: Scalar, fromRange: boolean): FormulaError | undefined => {
    if (isError(item)) return item;
    if (item === null) {
      if (!fromRange) numbers.push(0);
      return undefined;
    }
    if (item === '') {
      if (fromRange) {
        numbers.push(0);
        return undefined;
      }
      return error('#VALUE!');
    }
    if (typeof item === 'number') {
      numbers.push(item);
      return undefined;
    }
    if (typeof item === 'boolean') {
      numbers.push(item ? 1 : 0);
      return undefined;
    }
    if (fromRange) {
      numbers.push(0);
      return undefined;
    }
    const parsed = ctx.number(item);
    if (!Number.isFinite(parsed)) return error('#VALUE!');
    numbers.push(parsed);
    return undefined;
  };
  for (const arg of args) {
    const value = ctx.evaluate(arg, true);
    if (isError(value)) return value;
    if (isRange(value)) {
      for (const range of value) for (const item of ctx.values(range)) {
        const failed = push(item, true);
        if (failed) return failed;
      }
    } else if (isArray(value)) {
      for (const item of arrayValues(value)) {
        const failed = push(item, true);
        if (failed) return failed;
      }
    } else {
      const failed = push(ctx.scalar(value), false);
      if (failed) return failed;
    }
  }
  return numbers;
}

function moments(values: readonly number[]): { mean: number; sample: number; population: number } | FormulaError {
  if (!values.length) return error('#NUM!');
  const mean = meanOf(values);
  let sum = 0;
  for (const value of values) {
    const delta = value - mean;
    sum += delta * delta;
  }
  return { mean, sample: values.length > 1 ? sum / (values.length - 1) : Number.NaN, population: sum / values.length };
}

function percentRank(values: readonly number[], target: number, digits: number, exclusive: boolean): Scalar {
  if (values.length < 1) return error('#NUM!');
  if (values.length === 1) {
    if (target !== values[0]!) return error('#N/A');
    return exclusive ? 0.5 : 1;
  }
  const sorted = [...values].sort((left, right) => left - right);
  const n = sorted.length;
  if (target < sorted[0]! || target > sorted[n - 1]!) return error('#N/A');
  let index = 0;
  while (index < n && sorted[index]! < target) index++;
  let rank: number;
  if (index < n && sorted[index] === target) {
    rank = index;
  } else {
    const span = sorted[index]! - sorted[index - 1]!;
    rank = span !== 0 ? (index - 1) + (target - sorted[index - 1]!) / span : index - 1;
  }
  const raw = exclusive ? (rank + 1) / (n + 1) : rank / (n - 1);
  const factor = 10 ** digits;
  const scaled = raw * factor;
  const nearest = Math.round(scaled);
  const cleaned = Math.abs(scaled - nearest) <= 1e-8 * Math.max(1, Math.abs(nearest)) ? nearest : scaled;
  const truncated = cleaned < 0 ? Math.ceil(cleaned) : Math.floor(cleaned + 1e-12);
  return out(truncated / factor);
}

interface Design {
  readonly y: number[];
  readonly rows: number[][];
  readonly intercept: boolean;
  readonly columnResult: boolean;
}

function cellNumber(value: Scalar, ctx: FunctionContext): number | null | FormulaError {
  if (isError(value)) return value;
  if (value === null || value === '') return null;
  if (typeof value === 'number') return value;
  if (typeof value === 'boolean') return value ? 1 : 0;
  const parsed = ctx.number(value);
  return Number.isFinite(parsed) ? parsed : null;
}

function readGrid(expr: FormulaExpression, ctx: FunctionContext): { rows: number; cols: number; cells: Scalar[] } | FormulaError {
  const value = ctx.evaluate(expr, true);
  if (isError(value)) return value;
  if (isOmitted(value)) return error('#N/A');
  const array = ctx.arrayOf(value);
  if (!array) return error('#VALUE!');
  const cells: Scalar[] = [];
  for (let row = 0; row < array.rows; row++) {
    for (let column = 0; column < array.columns; column++) cells.push(array.at(row, column));
  }
  return { rows: array.rows, cols: array.columns, cells };
}

function buildDesign(
  yGrid: { rows: number; cols: number; cells: Scalar[] },
  xGrid: { rows: number; cols: number; cells: Scalar[] } | undefined,
  intercept: boolean,
  ctx: FunctionContext,
  positiveY: boolean,
): Design | FormulaError {
  const columnResult = !(yGrid.rows === 1 && yGrid.cols > 1);
  const observations = columnResult ? yGrid.rows : yGrid.cols;
  const yWidth = columnResult ? yGrid.cols : yGrid.rows;
  if (yWidth !== 1) return error('#REF!');
  let variables = 1;
  if (xGrid) {
    const xObservations = columnResult ? xGrid.rows : xGrid.cols;
    if (xObservations !== observations) return error('#REF!');
    variables = columnResult ? xGrid.cols : xGrid.rows;
  }
  const y: number[] = [];
  const rows: number[][] = [];
  for (let i = 0; i < observations; i++) {
    const yCell = cellNumber(yGrid.cells[columnResult ? i * yGrid.cols : i]!, ctx);
    if (isError(yCell)) return yCell;
    if (yCell === null) return error('#VALUE!');
    if (positiveY && !(yCell > 0)) return error('#NUM!');
    const predictors: number[] = [];
    for (let variable = 0; variable < variables; variable++) {
      const raw = xGrid
        ? xGrid.cells[columnResult ? i * xGrid.cols + variable : variable * xGrid.cols + i]!
        : i + 1;
      const xCell = typeof raw === 'number' ? raw : cellNumber(raw, ctx);
      if (isError(xCell)) return xCell;
      if (xCell === null) return error('#VALUE!');
      predictors.push(xCell);
    }
    y.push(positiveY ? Math.log(yCell) : yCell);
    rows.push(predictors);
  }
  if (!y.length || y.length < (intercept ? variables + 1 : variables)) return error('#NUM!');
  return { y, rows, intercept, columnResult };
}

interface Fit {
  readonly beta: number[];
  readonly inverse: number[][];
  readonly sst: number;
  readonly ssresid: number;
  readonly ssreg: number;
  readonly df: number;
  readonly regDf: number;
  readonly r2: number;
  readonly sey: number;
  readonly f: number;
}

function fitDesign(design: Design): Fit | FormulaError {
  const n = design.y.length;
  const p = design.rows[0]!.length;
  const k = p + (design.intercept ? 1 : 0);
  const xtx: number[][] = Array.from({ length: k }, () => Array.from({ length: k }, () => 0));
  const xty = Array.from({ length: k }, () => 0);
  for (let i = 0; i < n; i++) {
    const point = design.intercept ? [1, ...design.rows[i]!] : design.rows[i]!;
    for (let a = 0; a < k; a++) {
      xty[a] = xty[a]! + point[a]! * design.y[i]!;
      for (let b = 0; b < k; b++) xtx[a]![b] = xtx[a]![b]! + point[a]! * point[b]!;
    }
  }
  const solved = solveNormal(xtx, xty);
  if (!solved) return error('#NUM!');
  let ssresid = 0;
  let sum = 0;
  for (const value of design.y) sum += value;
  const mean = sum / n;
  let sst = 0;
  for (let i = 0; i < n; i++) {
    const predicted = predictLog(solved.beta, design.intercept, design.rows[i]!);
    const residual = design.y[i]! - predicted;
    ssresid += residual * residual;
    const centered = design.intercept ? design.y[i]! - mean : design.y[i]!;
    sst += centered * centered;
  }
  if (ssresid < 0) ssresid = 0;
  const ssreg = Math.max(0, sst - ssresid);
  const df = n - k;
  const regDf = design.intercept ? k - 1 : k;
  const sey = df > 0 ? Math.sqrt(ssresid / df) : Number.NaN;
  const r2 = sst === 0 ? (ssresid === 0 ? 1 : Number.NaN) : 1 - ssresid / sst;
  const f = df > 0 && regDf > 0 ? (ssreg / regDf) / (ssresid / df) : Number.NaN;
  return { beta: solved.beta, inverse: solved.inverse, sst, ssresid, ssreg, df, regDf, r2, sey, f };
}

function predictLog(beta: readonly number[], intercept: boolean, predictors: readonly number[]): number {
  let value = intercept ? beta[0]! : 0;
  for (let i = 0; i < predictors.length; i++) value += beta[(intercept ? 1 : 0) + i]! * predictors[i]!;
  return value;
}

function solveNormal(xtx: number[][], xty: number[]): { beta: number[]; inverse: number[][] } | null {
  const k = xty.length;
  const augmented = xtx.map((row, index) => [
    ...row,
    ...Array.from({ length: k }, (_, column) => index === column ? 1 : 0),
    xty[index]!,
  ]);
  for (let column = 0; column < k; column++) {
    let pivot = column;
    for (let row = column + 1; row < k; row++) {
      if (Math.abs(augmented[row]![column]!) > Math.abs(augmented[pivot]![column]!)) pivot = row;
    }
    let scale = 0;
    for (let c = 0; c < k; c++) scale += Math.abs(augmented[pivot]![c]!);
    if (scale === 0 || Math.abs(augmented[pivot]![column]!) <= 1e-12 * scale) return null;
    if (pivot !== column) {
      const swap = augmented[column]!;
      augmented[column] = augmented[pivot]!;
      augmented[pivot] = swap;
    }
    const pivotRow = augmented[column]!;
    const pivotValue = pivotRow[column]!;
    for (let cursor = column; cursor < pivotRow.length; cursor++) pivotRow[cursor] = pivotRow[cursor]! / pivotValue;
    for (let row = 0; row < k; row++) {
      if (row === column) continue;
      const factor = augmented[row]![column]!;
      if (factor === 0) continue;
      for (let cursor = column; cursor < augmented[row]!.length; cursor++) {
        augmented[row]![cursor] = augmented[row]![cursor]! - factor * pivotRow[cursor]!;
      }
    }
  }
  return {
    beta: augmented.map(row => row[2 * k]!),
    inverse: augmented.map(row => row.slice(k, 2 * k)),
  };
}

function displayOrder<T>(values: readonly T[], intercept: boolean, forced: T): T[] {
  const slopes = intercept ? values.slice(1) : values.slice();
  slopes.reverse();
  slopes.push(intercept ? values[0]! : forced);
  return slopes;
}

function regressionArray(design: Design, stats: boolean, exponential: boolean): Scalar | ReturnType<typeof arrayFromMatrix> | FormulaError {
  const fit = fitDesign(design);
  if (isError(fit)) return fit;
  const stderr = fit.beta.map((_, index) => fit.sey * Math.sqrt(Math.max(0, fit.inverse[index]![index]!)));
  const shown = displayOrder(exponential ? fit.beta.map(value => Math.exp(value)) : fit.beta, design.intercept, exponential ? 1 : 0);
  const shownError = displayOrder(stderr, design.intercept, Number.NaN);
  const width = stats ? Math.max(shown.length, 2) : shown.length;
  const height = stats ? 5 : 1;
  const cells: Scalar[] = Array.from({ length: width * height }, () => error('#N/A'));
  const put = (row: number, column: number, value: Scalar) => {
    if (column < width) cells[row * width + column] = value;
  };
  shown.forEach((value, index) => put(0, index, out(value)));
  if (stats) {
    shownError.forEach((value, index) => put(1, index, Number.isFinite(value) ? (fit.df >= 1 ? out(value) : error('#NUM!')) : error('#N/A')));
    put(2, 0, out(fit.r2));
    put(2, 1, fit.df >= 1 ? out(fit.sey) : error('#NUM!'));
    put(3, 0, fit.df >= 1 && fit.regDf >= 1 ? out(fit.f) : error('#NUM!'));
    put(3, 1, fit.df);
    put(4, 0, out(fit.ssreg));
    put(4, 1, out(fit.ssresid));
  }
  return arrayFromMatrix(height, width, cells);
}

function regressionInputs(
  args: readonly FormulaExpression[],
  ctx: FunctionContext,
  knownXIndex: number,
  constIndex: number,
  positiveY: boolean,
): Design | FormulaError {
  const yGrid = readGrid(args[0]!, ctx);
  if (isError(yGrid)) return yGrid;
  let xGrid: { rows: number; cols: number; cells: Scalar[] } | undefined;
  if (knownXIndex < args.length) {
    const probed = ctx.evaluate(args[knownXIndex]!, true);
    if (isError(probed)) return probed;
    if (!isOmitted(probed)) {
      const grid = readGrid(args[knownXIndex]!, ctx);
      if (isError(grid)) return grid;
      xGrid = grid;
    }
  }
  const intercept = constIndex < args.length ? flag(args[constIndex]!, ctx, true) : true;
  if (isError(intercept)) return intercept;
  const yText = scalarText(args[0]!, ctx);
  if (yText) return yText;
  if (xGrid) {
    const xText = scalarText(args[knownXIndex]!, ctx);
    if (xText) return xText;
  }
  return buildDesign(yGrid, xGrid, intercept, ctx, positiveY);
}

function scalarText(expr: FormulaExpression, ctx: FunctionContext): FormulaError | undefined {
  const value = ctx.evaluate(expr, true);
  if (isError(value)) return value;
  if (isRange(value) || isArray(value) || isOmitted(value)) return undefined;
  const scalar = ctx.scalar(value);
  if (typeof scalar !== 'string') return undefined;
  return Number.isFinite(ctx.number(scalar)) ? undefined : error('#VALUE!');
}

function predictGrid(
  design: Design,
  newRows: { readonly rows: number[][]; readonly outRows: number; readonly outCols: number } | undefined,
  exponential: boolean,
): Scalar | ReturnType<typeof arrayFromMatrix> | FormulaError {
  const fit = fitDesign(design);
  if (isError(fit)) return fit;
  const source = newRows ? newRows.rows : design.rows;
  const cells = source.map(row => {
    const linear = predictLog(fit.beta, design.intercept, row);
    return out(exponential ? Math.exp(linear) : linear);
  });
  if (newRows) return arrayFromMatrix(newRows.outRows, newRows.outCols, cells);
  return design.columnResult ? arrayFromMatrix(cells.length, 1, cells) : arrayFromMatrix(1, cells.length, cells);
}

function newPredictors(
  expr: FormulaExpression,
  ctx: FunctionContext,
  variables: number,
  columnResult: boolean,
): { readonly rows: number[][]; readonly outRows: number; readonly outCols: number } | FormulaError {
  const grid = readGrid(expr, ctx);
  if (isError(grid)) return grid;
  if (variables === 1) {
    const rows: number[][] = [];
    for (const raw of grid.cells) {
      const value = cellNumber(raw, ctx);
      if (isError(value)) return value;
      if (value === null) return error('#VALUE!');
      rows.push([value]);
    }
    return { rows, outRows: grid.rows, outCols: grid.cols };
  }
  const observations = columnResult ? grid.rows : grid.cols;
  const width = columnResult ? grid.cols : grid.rows;
  if (width !== variables) return error('#REF!');
  const rows: number[][] = [];
  for (let i = 0; i < observations; i++) {
    const predictors: number[] = [];
    for (let variable = 0; variable < variables; variable++) {
      const raw = grid.cells[columnResult ? i * grid.cols + variable : variable * grid.cols + i]!;
      const value = cellNumber(raw, ctx);
      if (isError(value)) return value;
      if (value === null) return error('#VALUE!');
      predictors.push(value);
    }
    rows.push(predictors);
  }
  return { rows, outRows: columnResult ? observations : 1, outCols: columnResult ? 1 : observations };
}

interface EtsModel {
  readonly alpha: number;
  readonly beta: number;
  readonly gamma: number;
  readonly level: number;
  readonly trend: number;
  readonly season: number[];
  readonly period: number;
  readonly errors: number[];
  readonly fitted: number[];
  readonly trends: number[];
  readonly mase: number;
  readonly smape: number;
  readonly mae: number;
  readonly rmse: number;
  readonly step: number;
  readonly origin: number;
  readonly count: number;
}

function aggregateGroup(values: readonly number[], kind: number): number {
  if (!values.length) return Number.NaN;
  if (kind === 2 || kind === 3) return values.length;
  if (kind === 4) return Math.max(...values);
  if (kind === 6) return Math.min(...values);
  if (kind === 7) return values.reduce((sum, value) => sum + value, 0);
  if (kind === 5) {
    const sorted = [...values].sort((left, right) => left - right);
    const mid = sorted.length >>> 1;
    return sorted.length % 2 === 1 ? sorted[mid]! : (sorted[mid - 1]! + sorted[mid]!) / 2;
  }
  return meanOf(values);
}

function prepareSeries(
  valuesExpr: FormulaExpression,
  timeExpr: FormulaExpression,
  completion: number,
  aggregation: number,
  ctx: FunctionContext,
): { y: number[]; step: number; origin: number } | FormulaError {
  const values = collectFlat(valuesExpr, ctx);
  const times = collectFlat(timeExpr, ctx);
  if (isError(values)) return values;
  if (isError(times)) return times;
  if (values.length !== times.length || !values.length) return error('#N/A');
  const groups = new Map<number, number[]>();
  for (let i = 0; i < values.length; i++) {
    const time = cellNumber(times[i]!, ctx);
    if (isError(time)) return time;
    if (time === null) return error('#VALUE!');
    const point = cellNumber(values[i]!, ctx);
    if (isError(point)) return point;
    const bucket = groups.get(time) ?? [];
    if (point !== null) bucket.push(point);
    else if (aggregation === 3) bucket.push(0);
    groups.set(time, bucket);
  }
  const stamps = [...groups.keys()].sort((left, right) => left - right);
  if (stamps.length < 2) return error('#DIV/0!');
  const observed = new Map<number, number>();
  for (const stamp of stamps) {
    const aggregated = aggregateGroup(groups.get(stamp) ?? [], aggregation);
    if (Number.isFinite(aggregated)) observed.set(stamp, aggregated);
  }
  let step = Infinity;
  for (let i = 1; i < stamps.length; i++) step = Math.min(step, stamps[i]! - stamps[i - 1]!);
  if (!(step > 0)) return error('#NUM!');
  const origin = stamps[0]!;
  const last = stamps[stamps.length - 1]!;
  const slots = Math.round((last - origin) / step);
  if (slots < 1 || slots > 100000) return error('#NUM!');
  if (Math.abs(origin + slots * step - last) > 1e-6 * (1 + Math.abs(last))) return error('#NUM!');
  const slotMap = new Map<number, number>();
  for (const stamp of stamps) {
    const index = Math.round((stamp - origin) / step);
    if (Math.abs(origin + index * step - stamp) > 1e-6 * (1 + Math.abs(stamp))) return error('#NUM!');
    const value = observed.get(stamp);
    if (value !== undefined) slotMap.set(index, value);
  }
  const series: number[] = [];
  for (let index = 0; index <= slots; index++) {
    const value = slotMap.get(index);
    series.push(value !== undefined ? value : Number.NaN);
  }
  if (completion === 1) {
    for (let index = 0; index < series.length; index++) {
      if (Number.isFinite(series[index]!)) continue;
      let previous = index - 1;
      while (previous >= 0 && !Number.isFinite(series[previous]!)) previous--;
      let next = index + 1;
      while (next < series.length && !Number.isFinite(series[next]!)) next++;
      if (previous < 0 || next >= series.length) return error('#NUM!');
      const weight = (index - previous) / (next - previous);
      series[index] = series[previous]! + weight * (series[next]! - series[previous]!);
    }
  } else {
    for (let index = 0; index < series.length; index++) if (!Number.isFinite(series[index]!)) series[index] = 0;
  }
  return { y: series, step, origin };
}

function detectPeriod(values: readonly number[]): number {
  const n = values.length;
  const maxLag = Math.min(8760, Math.floor(n / 2));
  if (maxLag < 2) return 1;
  const mean = meanOf(values);
  let variance = 0;
  for (const value of values) variance += (value - mean) ** 2;
  if (variance === 0) return 1;
  let bestLag = 1;
  let best = 0;
  const scores: number[] = [];
  for (let lag = 2; lag <= maxLag; lag++) {
    let cov = 0;
    for (let i = lag; i < n; i++) cov += (values[i]! - mean) * (values[i - lag]! - mean);
    const score = cov / variance;
    scores[lag] = score;
    if (score > best) {
      best = score;
      bestLag = lag;
    }
  }
  if (!(best > 0.3)) return 1;
  for (let lag = 2; lag < bestLag; lag++) {
    if (bestLag % lag === 0 && (scores[lag] ?? 0) >= best * 0.9) return lag;
  }
  return bestLag;
}

interface EtsStart {
  readonly level: number;
  readonly trend: number;
  readonly season: number[];
}

interface EtsRun {
  readonly level: number;
  readonly trend: number;
  readonly season: number[];
  readonly errors: number[];
  readonly fitted: number[];
  readonly trends: number[];
}

/** Excel's gamma and seasonal buffer for a model without a season. */
const ETS_NO_GAMMA = 2.220446049250313e-16;
const ETS_NO_SEASON = 2;

/**
 * Excel's candidate parameters, (alpha, beta) or (alpha, beta, gamma) in the order Excel tries them: the first with
 * the least squared errors wins. The tables are the candidate sets measured from Excel 16.
 */
const ETS_PLAIN: readonly number[] = [
  0.9, 0.001, 0.75, 0.001, 0.5, 0.001, 0.25, 0.001, 0.126, 0.001, 0.1, 0.001, 0.002, 0.001, 0.833333, 0.0833333,
  0.166667, 0.0833333, 0.998, 0.099, 0.1, 0.099, 0.126, 0.125, 0.666667, 0.166667, 0.333333, 0.166667, 0.998, 0.249,
  0.25, 0.249, 0.5, 0.25, 0.998, 0.499, 0.5, 0.499, 0.666667, 0.5, 0.998, 0.749, 0.75, 0.749, 0.833333, 0.75, 0.998,
  0.899, 0.9, 0.899,
];

const ETS_SEASONAL: readonly number[] = [
  0.751, 0.001, 0.001, 0.501, 0.001, 0.001, 0.251, 0.001, 0.001, 0.126, 0.001, 0.001, 0.998, 0.099, 0.001, 0.126,
  0.125, 0.001, 0.998, 0.249, 0.001, 0.5, 0.25, 0.001, 0.251, 0.25, 0.001, 0.998, 0.499, 0.001, 0.501, 0.5, 0.001,
  0.998, 0.749, 0.001, 0.751, 0.75, 0.001, 0.998, 0.899, 0.001, 0.833333, 0.0833333, 0.0833333, 0.166667, 0.0833333,
  0.0833333, 0.833333, 0.75, 0.0833333, 0.9, 0.001, 0.099, 0.9, 0.899, 0.099, 0.002, 0.001, 0.125, 0.666667, 0.166667,
  0.166667, 0.333333, 0.166667, 0.166667, 0.666667, 0.5, 0.166667, 0.75, 0.001, 0.249, 0.75, 0.749, 0.249, 0.251,
  0.001, 0.25, 0.002, 0.001, 0.25, 0.5, 0.25, 0.25, 0.251, 0.25, 0.25, 0.5, 0.001, 0.499, 0.5, 0.499, 0.499, 0.002,
  0.001, 0.5, 0.333333, 0.166667, 0.5, 0.25, 0.001, 0.749, 0.25, 0.249, 0.749, 0.002, 0.001, 0.75, 0.166667,
  0.0833333, 0.75, 0.1, 0.001, 0.899, 0.1, 0.099, 0.899,
];

/** The least-squares line through points: its slope and intercept, summed in the order of the points. */
function etsLine(xs: readonly number[], ys: readonly number[]): [number, number] {
  const n = xs.length;
  if (n < 2) return [0, n ? ys[0]! : 0];
  let sx = 0;
  let sy = 0;
  let sxx = 0;
  let sxy = 0;
  for (let i = 0; i < n; i++) {
    sx += xs[i]!;
    sy += ys[i]!;
    sxx += xs[i]! * xs[i]!;
    sxy += xs[i]! * ys[i]!;
  }
  const den = n * sxx - sx * sx;
  const slope = den ? (n * sxy - sx * sy) / den : 0;
  return [slope, (sy - slope * sx) / n];
}

const etsPlaces = (from: number, to: number): number[] => Array.from({ length: to - from + 1 }, (_, index) => from + index);

const etsSlope = (values: readonly number[]): number => etsLine(etsPlaces(1, values.length), values)[0];

/**
 * A short series extended to 3.5 seasons for the start and the choice of parameters: each new point is the first point
 * of its place in the season moved along a slope, the slope of the series without a season, the mean slope of the
 * first four points of each place with one.
 */
function etsExtended(values: readonly number[], period: number, seasonal: boolean): number[] {
  const out = [...values];
  const target = Math.ceil(3.5 * period);
  if (out.length >= target) return out;
  let slope = 0;
  if (!seasonal) slope = etsSlope(values);
  else {
    for (let offset = 0; offset < period; offset++) {
      const phase: number[] = [];
      for (let index = offset; index < values.length && phase.length < 4; index += period) phase.push(values[index]!);
      slope += etsSlope(phase);
    }
    slope = slope / period / period;
  }
  for (let index = out.length; index < target; index++) {
    const offset = index % period;
    out.push(values[offset]! + (index - offset) * slope);
  }
  return out;
}

/**
 * The start: the seasonal states, the trend and the level before the first point, so that its forecast is its value.
 * The seasonal states are the mean deviations from a moving average of two seasons over the first five seasons at
 * most, each deviation taken at a point half a season less one into its window, centred to a sum of 0.
 */
function etsStartOf(values: readonly number[], period: number, seasonal: boolean): EtsStart {
  const season = Array.from({ length: period }, () => 0);
  let level = values[0]!;
  if (seasonal) {
    const end = Math.min(values.length, 5 * period);
    const count = end - 2 * period;
    const averages: number[] = [];
    let window = 0;
    for (let index = 0; index < end; index++) {
      if (index >= 2 * period) {
        averages.push(window / (2 * period));
        window -= values[index - 2 * period]!;
      }
      window += values[index]!;
    }
    const shift = (period >> 1) - 1;
    for (let offset = 0; offset < period; offset++) {
      let total = 0;
      let seen = 0;
      for (let index = offset; index < count; index += period) {
        total = total + values[index + shift]! - averages[index]!;
        seen++;
      }
      season[(offset + shift) % period] = total / seen;
    }
    level = values[0]! - season[0]!;
    let sum = 0;
    for (let offset = period - 1; offset >= 0; offset--) sum += season[offset]!;
    const mean = sum / period;
    for (let offset = 0; offset < period; offset++) season[offset] = season[offset]! - mean;
    level += mean;
  }
  const trend = etsSlope(values.map((value, index) => value - season[index % period]!));
  return { level: level - trend, trend, season };
}

/** The points the parameters are fitted on: past them a run forecasts without learning from its errors. */
function etsTrainedOf(n: number, period: number): number {
  if (n <= 10) return n;
  const held = Math.min(Math.trunc(0.4 * n), Math.max(n - Math.trunc(0.8 * n), 2 * period, 10));
  return n - held;
}

/**
 * The error-correction recursions: the forecast l + b + s, the error e = y − f, then l ← l + b + αe, b ← b + βe and
 * s ← s + γe up to `trained` points; past them the level moves along the trend and the season repeats.
 */
function etsRun(
  values: readonly number[],
  alpha: number,
  beta: number,
  gamma: number,
  start: EtsStart,
  trained = values.length,
  bound = Infinity,
): EtsRun | undefined {
  const season = [...start.season];
  const period = season.length;
  let level = start.level;
  let trend = start.trend;
  const errors: number[] = [];
  const fitted: number[] = [];
  const trends: number[] = [];
  let loss = 0;
  for (let index = 0; index < values.length; index++) {
    const offset = index % period;
    const forecast = level + trend + season[offset]!;
    const residual = values[index]! - forecast;
    loss += residual * residual;
    if (loss > bound) return undefined;
    errors.push(residual);
    fitted.push(forecast);
    if (index < trained) {
      level = alpha * residual + trend + level;
      trend = beta * residual + trend;
      season[offset] = gamma * residual + season[offset]!;
    } else level += trend;
    trends.push(trend);
  }
  return { level, trend, season, errors, fitted, trends };
}

function etsSumSquares(values: readonly number[]): number {
  let sum = 0;
  for (const value of values) sum += value * value;
  return sum;
}

/**
 * Whether the trend after the first half of a series of more than 10 points (all of a shorter one) wanders more
 * than its mean, or its mean is 0.
 */
function etsWanders(trends: readonly number[], n: number): boolean {
  const from = n > 10 ? n >> 1 : 0;
  let sum = 0;
  let squares = 0;
  let used = 0;
  for (let index = from + 1; index < n; index++) {
    sum += trends[index]!;
    squares += trends[index]! * trends[index]!;
    used++;
  }
  if (used === 0) return true;
  const mean = sum / used;
  const variance = used > 1 ? Math.max(0, (squares - (sum * sum) / used) / (used - 1)) : 0;
  const deviation = Math.sqrt(variance);
  return mean === 0 || Math.abs(deviation / mean) > 1;
}

/** MASE, SMAPE, MAE and RMSE of the one-step errors past the trained points (all of them where none are held). */
function etsAccuracy(values: readonly number[], run: EtsRun, trained: number): { mase: number; smape: number; mae: number; rmse: number } {
  const n = values.length;
  const from = trained < n ? trained : 0;
  const count = n - from;
  let absolute = 0;
  let squares = 0;
  let symmetric = 0;
  for (let index = from; index < n; index++) {
    const residual = run.errors[index]!;
    absolute += Math.abs(residual);
    squares += residual * residual;
    if (values[index] || run.fitted[index]) symmetric += Math.abs(residual) / (Math.abs(values[index]!) + Math.abs(run.fitted[index]!));
  }
  let scale = 0;
  for (let index = 1; index < trained; index++) scale += Math.abs(values[index]! - values[index - 1]!);
  const denom = trained > 1 ? scale / (trained - 1) : 0;
  const mae = absolute / count;
  return { mase: denom ? mae / denom : 0, smape: (symmetric * 2) / count, mae, rmse: Math.sqrt(squares / count) };
}

/** Between whole steps along the line between their values, the whole part of a fractional step taken toward 0. */
function etsBetween(at: (step: number) => number, steps: number): number {
  const whole = Math.trunc(steps);
  if (steps === whole) return at(whole);
  const first = at(whole);
  return (steps - whole) * (at(whole + 1) - first) + first;
}

/**
 * The fitted model of a series at a season of `period` points (1 for none): the candidate with the least squared
 * errors over the extended series, run again over the series itself. Where its trend wanders more than its mean (or
 * the mean is 0), the forecast continues from the last value along the starting trend and beta is reported as 0.001.
 */
function fitEts(values: readonly number[], requested: number): EtsModel | FormulaError {
  const period = requested === 1 ? detectPeriod(values) : requested === 0 ? 1 : requested;
  if (period > 8760 || values.length < 3 || (period > 1 && period > values.length)) return error('#NUM!');
  const seasonal = period > 1;
  const seasonPeriod = seasonal ? period : ETS_NO_SEASON;
  const extended = etsExtended(values, seasonPeriod, seasonal);
  const start = etsStartOf(extended, seasonPeriod, seasonal);
  const table = seasonal ? ETS_SEASONAL : ETS_PLAIN;
  const width = seasonal ? 3 : 2;
  const trained = etsTrainedOf(extended.length, seasonPeriod);
  let best = Infinity;
  let chosen = 0;
  for (let index = 0; index < table.length; index += width) {
    const run = etsRun(extended, table[index]!, table[index + 1]!, seasonal ? table[index + 2]! : ETS_NO_GAMMA, start, trained, best);
    if (!run) continue;
    const loss = etsSumSquares(run.errors);
    if (loss < best) {
      best = loss;
      chosen = index;
      if (loss === 0) break;
    }
  }
  const alpha = table[chosen]!;
  let beta = table[chosen + 1]!;
  const gamma = seasonal ? table[chosen + 2]! : ETS_NO_GAMMA;
  const count = values.length;
  const run = etsRun(values, alpha, beta, gamma, start);
  if (!run) return error('#NUM!');
  let level = run.level;
  let trend = run.trend;
  if (etsWanders(run.trends, count)) {
    level = values[count - 1]! - run.season[(count - 1) % seasonPeriod]!;
    trend = start.trend;
    beta = 0.001;
  }
  const accuracy = etsAccuracy(values, run, etsTrainedOf(count, seasonPeriod));
  return {
    alpha, beta, gamma, level, trend,
    season: run.season,
    period,
    errors: run.errors,
    fitted: run.fitted,
    trends: run.trends,
    ...accuracy,
    step: 0,
    origin: 0,
    count,
  };
}

function forecastAt(model: EtsModel, steps: number): number {
  const period = model.season.length;
  return etsBetween(step => step * model.trend + model.level + model.season[(((model.count + step - 1) % period) + period) % period]!, steps);
}

/**
 * The variance of the h-step forecast over that of one step, of the AAA model: 1 + Σ (α + βj + γ[j a whole number of
 * seasons])², j = 1…h − 1, 0 at no step.
 */
function etsSpread(model: EtsModel, period: number, steps: number): number {
  return etsBetween(step => {
    let weight = step > 0 ? 1 : 0;
    for (let index = 1; index < step; index++) {
      weight += (model.alpha + model.beta * index + (period > 0 && index % period === 0 ? model.gamma : 0)) ** 2;
    }
    return weight;
  }, steps);
}

function optionalExpr(expr: FormulaExpression | undefined, ctx: FunctionContext, fallback: number): number | FormulaError {
  if (!expr) return fallback;
  return optionalNum([expr], 0, ctx, fallback);
}

function etsFrom(
  values: FormulaExpression,
  timeline: FormulaExpression,
  seasonality: FormulaExpression | undefined,
  completion: FormulaExpression | undefined,
  aggregation: FormulaExpression | undefined,
  ctx: FunctionContext,
): EtsModel | FormulaError {
  const seasonArg = optionalExpr(seasonality, ctx, 1);
  const completionArg = optionalExpr(completion, ctx, 1);
  const aggregationArg = optionalExpr(aggregation, ctx, 1);
  if (isError(seasonArg)) return seasonArg;
  if (isError(completionArg)) return completionArg;
  if (isError(aggregationArg)) return aggregationArg;
  const season = Math.trunc(seasonArg);
  const fill = Math.trunc(completionArg);
  const aggregateCode = Math.trunc(aggregationArg);
  if (season < 0 || season > 8760 || (fill !== 0 && fill !== 1) || aggregateCode < 1 || aggregateCode > 7) return error('#NUM!');
  const prepared = prepareSeries(values, timeline, fill, aggregateCode, ctx);
  if (isError(prepared)) return prepared;
  const model = fitEts(prepared.y, season);
  if (isError(model)) return model;
  return { ...model, step: prepared.step, origin: prepared.origin };
}

function etsSteps(model: EtsModel, target: number): number | FormulaError {
  const horizon = (target - (model.origin + (model.count - 1) * model.step)) / model.step;
  const whole = Math.round(horizon);
  const steps = Math.abs(horizon - whole) * 1000 <= 1 ? whole : horizon;
  return model.count - 1 + Math.trunc(steps) < 0 ? error('#NUM!') : steps;
}

function metric(model: EtsModel, kind: number): number {
  if (kind === 4) return model.mase;
  if (kind === 5) return model.smape;
  if (kind === 6) return model.mae;
  return model.rmse;
}

export const longTailStatisticalFunctions: readonly FunctionSpec[] = [
  spec('Z.TEST', ['array', 'x', '[sigma]'], 2, (args, ctx) => {
    if (args.length < 2 || args.length > 3) return error('#VALUE!');
    const values = collectOne(args[0]!, ctx);
    const target = num(args[1]!, ctx);
    if (isError(values)) return values;
    if (isError(target)) return target;
    if (!values.length) return error('#N/A');
    let sigma: number;
    if (args.length < 3 || isOmitted(ctx.evaluate(args[2]!))) {
      if (values.length < 2) return error('#DIV/0!');
      sigma = Math.sqrt(sampleVariance(values));
    } else {
      const supplied = num(args[2]!, ctx);
      if (isError(supplied)) return supplied;
      sigma = supplied;
    }
    if (!(sigma > 0)) return error('#NUM!');
    const z = (meanOf(values) - target) / (sigma / Math.sqrt(values.length));
    return out(1 - normSCdf(z));
  }),
  spec('T.TEST', ['array1', 'array2', 'tails', 'type'], 4, (args, ctx) => {
    if (args.length !== 4) return error('#VALUE!');
    const left = collectFlat(args[0]!, ctx);
    const right = collectFlat(args[1]!, ctx);
    const tails = num(args[2]!, ctx);
    const type = num(args[3]!, ctx);
    if (isError(left)) return left;
    if (isError(right)) return right;
    if (isError(tails)) return tails;
    if (isError(type)) return type;
    const tail = Math.trunc(tails);
    const kind = Math.trunc(type);
    if ((tail !== 1 && tail !== 2) || (kind !== 1 && kind !== 2 && kind !== 3)) return error('#NUM!');
    let t = 0;
    let df = 0;
    if (kind === 1) {
      if (left.length !== right.length) return error('#N/A');
      const deltas: number[] = [];
      for (let i = 0; i < left.length; i++) {
        if (typeof left[i] === 'number' && typeof right[i] === 'number') deltas.push((left[i] as number) - (right[i] as number));
        else if (isError(left[i]!)) return left[i] as FormulaError;
        else if (isError(right[i]!)) return right[i] as FormulaError;
      }
      if (deltas.length < 2) return error('#DIV/0!');
      const variance = sampleVariance(deltas);
      if (!(variance > 0)) return error('#DIV/0!');
      t = meanOf(deltas) / Math.sqrt(variance / deltas.length);
      df = deltas.length - 1;
    } else {
      const a = numbersFrom(left);
      const b = numbersFrom(right);
      if (isError(a)) return a;
      if (isError(b)) return b;
      if (a.length < 2 || b.length < 2) return error('#DIV/0!');
      const varA = sampleVariance(a);
      const varB = sampleVariance(b);
      if (kind === 2) {
        df = a.length + b.length - 2;
        const pooled = ((a.length - 1) * varA + (b.length - 1) * varB) / df;
        if (!(pooled > 0)) return error('#DIV/0!');
        t = (meanOf(a) - meanOf(b)) / Math.sqrt(pooled * (1 / a.length + 1 / b.length));
      } else {
        const leftTerm = varA / a.length;
        const rightTerm = varB / b.length;
        if (!(leftTerm + rightTerm > 0)) return error('#DIV/0!');
        t = (meanOf(a) - meanOf(b)) / Math.sqrt(leftTerm + rightTerm);
        df = (leftTerm + rightTerm) ** 2 / (leftTerm ** 2 / (a.length - 1) + rightTerm ** 2 / (b.length - 1));
      }
    }
    const probability = tail === 1 ? 1 - studentCdf(Math.abs(t), df) : 2 * (1 - studentCdf(Math.abs(t), df));
    return out(Math.min(1, probability));
  }),
  spec('CHISQ.TEST', ['actual_range', 'expected_range'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const actual = readGrid(args[0]!, ctx);
    const expected = readGrid(args[1]!, ctx);
    if (isError(actual)) return actual;
    if (isError(expected)) return expected;
    if (actual.rows !== expected.rows || actual.cols !== expected.cols) return error('#N/A');
    let stat = 0;
    let count = 0;
    for (let i = 0; i < actual.cells.length; i++) {
      const left = cellNumber(actual.cells[i]!, ctx);
      const right = cellNumber(expected.cells[i]!, ctx);
      if (isError(left)) return left;
      if (isError(right)) return right;
      if (left === null && right === null) continue;
      if (left === null || right === null || !(right > 0)) return error('#NUM!');
      stat += (left - right) ** 2 / right;
      count++;
    }
    const freedom = actual.rows === 1 || actual.cols === 1 ? count - 1 : (actual.rows - 1) * (actual.cols - 1);
    if (count < 1 || freedom < 1) return error('#DIV/0!');
    return out(1 - chi2Cdf(stat, freedom));
  }),
  spec('F.TEST', ['array1', 'array2'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const left = collectOne(args[0]!, ctx);
    const right = collectOne(args[1]!, ctx);
    if (isError(left)) return left;
    if (isError(right)) return right;
    if (left.length < 2 || right.length < 2) return error('#DIV/0!');
    const varA = sampleVariance(left);
    const varB = sampleVariance(right);
    if (!(varA > 0) || !(varB > 0)) return error('#DIV/0!');
    const cdf = fCdf(varA / varB, left.length - 1, right.length - 1);
    return out(Math.min(1, 2 * Math.min(cdf, 1 - cdf)));
  }),
  spec('CONFIDENCE.NORM', ['alpha', 'standard_dev', 'size'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const alpha = num(args[0]!, ctx);
    const sd = num(args[1]!, ctx);
    const size = num(args[2]!, ctx);
    if (isError(alpha)) return alpha;
    if (isError(sd)) return sd;
    if (isError(size)) return size;
    const n = Math.trunc(size);
    if (!(alpha > 0) || !(alpha < 1) || !(sd > 0) || n < 1) return error('#NUM!');
    return out(normSInv(1 - alpha / 2) * sd / Math.sqrt(n));
  }),
  spec('CONFIDENCE.T', ['alpha', 'standard_dev', 'size'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const alpha = num(args[0]!, ctx);
    const sd = num(args[1]!, ctx);
    const size = num(args[2]!, ctx);
    if (isError(alpha)) return alpha;
    if (isError(sd)) return sd;
    if (isError(size)) return size;
    const n = Math.trunc(size);
    if (!(alpha > 0) || !(alpha < 1) || !(sd > 0) || n < 1) return error('#NUM!');
    if (n === 1) return error('#DIV/0!');
    return out(studentInvPositive(alpha, n - 1) * sd / Math.sqrt(n));
  }),
  spec('AVEDEV', ['number1', '[number2]'], 1, (args, ctx) => {
    if (!args.length) return error('#VALUE!');
    const values = collectNumbers(args, ctx);
    if (isError(values)) return values;
    if (!values.length) return error('#NUM!');
    const mean = meanOf(values);
    let sum = 0;
    for (const value of values) sum += Math.abs(value - mean);
    return out(sum / values.length);
  }, true),
  spec('DEVSQ', ['number1', '[number2]'], 1, (args, ctx) => {
    if (!args.length) return error('#VALUE!');
    const values = collectNumbers(args, ctx);
    if (isError(values)) return values;
    if (!values.length) return error('#NUM!');
    const mean = meanOf(values);
    let sum = 0;
    for (const value of values) sum += (value - mean) ** 2;
    return out(sum);
  }, true),
  spec('GEOMEAN', ['number1', '[number2]'], 1, (args, ctx) => {
    if (!args.length) return error('#VALUE!');
    const values = collectNumbers(args, ctx);
    if (isError(values)) return values;
    if (!values.length) return error('#NUM!');
    let sum = 0;
    for (const value of values) {
      if (!(value > 0)) return error('#NUM!');
      sum += Math.log(value);
    }
    return out(Math.exp(sum / values.length));
  }, true),
  spec('HARMEAN', ['number1', '[number2]'], 1, (args, ctx) => {
    if (!args.length) return error('#VALUE!');
    const values = collectNumbers(args, ctx);
    if (isError(values)) return values;
    if (!values.length) return error('#NUM!');
    let sum = 0;
    for (const value of values) {
      if (!(value > 0)) return error('#NUM!');
      sum += 1 / value;
    }
    return out(values.length / sum);
  }, true),
  spec('TRIMMEAN', ['array', 'percent'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const values = collectOne(args[0]!, ctx);
    const percent = num(args[1]!, ctx);
    if (isError(values)) return values;
    if (isError(percent)) return percent;
    if (percent < 0 || percent >= 1 || !values.length) return error('#NUM!');
    const sorted = [...values].sort((left, right) => left - right);
    const drop = Math.floor(percent * sorted.length / 2);
    const kept = sorted.slice(drop, sorted.length - drop);
    if (!kept.length) return error('#NUM!');
    return out(meanOf(kept));
  }),
  spec('KURT', ['number1', '[number2]'], 1, (args, ctx) => {
    if (!args.length) return error('#VALUE!');
    const values = collectNumbers(args, ctx);
    if (isError(values)) return values;
    const n = values.length;
    if (n < 4) return error('#DIV/0!');
    const stats = moments(values);
    if (isError(stats) || !(stats.sample > 0)) return error('#DIV/0!');
    const sd = Math.sqrt(stats.sample);
    let fourth = 0;
    for (const value of values) fourth += ((value - stats.mean) / sd) ** 4;
    return out((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3)) * fourth - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3)));
  }, true),
  spec('SKEW', ['number1', '[number2]'], 1, (args, ctx) => {
    if (!args.length) return error('#VALUE!');
    const values = collectNumbers(args, ctx);
    if (isError(values)) return values;
    const n = values.length;
    if (n < 3) return error('#DIV/0!');
    const stats = moments(values);
    if (isError(stats) || !(stats.sample > 0)) return error('#DIV/0!');
    const sd = Math.sqrt(stats.sample);
    let third = 0;
    for (const value of values) third += ((value - stats.mean) / sd) ** 3;
    return out(n / ((n - 1) * (n - 2)) * third);
  }, true),
  spec('SKEW.P', ['number1', '[number2]'], 1, (args, ctx) => {
    if (!args.length) return error('#VALUE!');
    const values = collectNumbers(args, ctx);
    if (isError(values)) return values;
    const n = values.length;
    if (n < 3) return error('#DIV/0!');
    const stats = moments(values);
    if (isError(stats) || !(stats.population > 0)) return error('#DIV/0!');
    const sd = Math.sqrt(stats.population);
    let third = 0;
    for (const value of values) third += ((value - stats.mean) / sd) ** 3;
    return out(third / n);
  }, true),
  spec('FISHER', ['x'], 1, (args, ctx) => {
    if (args.length !== 1) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    if (isError(x)) return x;
    if (x <= -1 || x >= 1) return error('#NUM!');
    return out(0.5 * Math.log((1 + x) / (1 - x)));
  }),
  spec('FISHERINV', ['y'], 1, (args, ctx) => {
    if (args.length !== 1) return error('#VALUE!');
    const y = num(args[0]!, ctx);
    if (isError(y)) return y;
    return out(Math.tanh(y));
  }),
  spec('STANDARDIZE', ['x', 'mean', 'standard_dev'], 3, (args, ctx) => {
    if (args.length !== 3) return error('#VALUE!');
    const x = num(args[0]!, ctx);
    const mean = num(args[1]!, ctx);
    const sd = num(args[2]!, ctx);
    if (isError(x)) return x;
    if (isError(mean)) return mean;
    if (isError(sd)) return sd;
    if (!(sd > 0)) return error('#NUM!');
    return out((x - mean) / sd);
  }),
  spec('PROB', ['x_range', 'prob_range', 'lower_limit', '[upper_limit]'], 3, (args, ctx) => {
    if (args.length < 3 || args.length > 4) return error('#VALUE!');
    const xs = collectFlat(args[0]!, ctx);
    const ps = collectFlat(args[1]!, ctx);
    const lower = num(args[2]!, ctx);
    const upper = optionalNum(args, 3, ctx, Number.NaN);
    if (isError(xs)) return xs;
    if (isError(ps)) return ps;
    if (isError(lower)) return lower;
    if (isError(upper)) return upper;
    if (xs.length !== ps.length) return error('#N/A');
    const hi = Number.isNaN(upper) ? lower : upper;
    let total = 0;
    let matched = 0;
    for (let i = 0; i < xs.length; i++) {
      const x = cellNumber(xs[i]!, ctx);
      const p = cellNumber(ps[i]!, ctx);
      if (isError(x)) return x;
      if (isError(p)) return p;
      if (x === null && p === null) continue;
      if (x === null || p === null || p < 0 || p > 1) return error('#NUM!');
      total += p;
      if (x >= Math.min(lower, hi) && x <= Math.max(lower, hi)) matched += p;
    }
    if (Math.abs(total - 1) > 1e-12) return error('#NUM!');
    return out(matched);
  }),
  spec('FREQUENCY', ['data_array', 'bins_array'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const data = collectOne(args[0]!, ctx);
    const bins = collectOne(args[1]!, ctx);
    if (isError(data)) return data;
    if (isError(bins)) return bins;
    const indexed = bins.map((value, index) => ({ value, index })).sort((a, b) => a.value - b.value || a.index - b.index);
    const counts = Array.from({ length: bins.length + 1 }, () => 0);
    for (const value of data) {
      let lo = 0;
      let hi = indexed.length;
      while (lo < hi) {
        const mid = (lo + hi) >>> 1;
        if (value <= indexed[mid]!.value) hi = mid;
        else lo = mid + 1;
      }
      if (lo < indexed.length) {
        const idx = indexed[lo]!.index;
        counts[idx] = counts[idx]! + 1;
      } else {
        counts[counts.length - 1] = counts[counts.length - 1]! + 1;
      }
    }
    return arrayFromMatrix(counts.length, 1, counts);
  }),
  spec('MODE.MULT', ['number1', '[number2]'], 1, (args, ctx) => {
    if (!args.length) return error('#VALUE!');
    const values = collectNumbers(args, ctx);
    if (isError(values)) return values;
    const counts = new Map<number, number>();
    for (const value of values) counts.set(value === 0 ? 0 : value, (counts.get(value === 0 ? 0 : value) ?? 0) + 1);
    let best = 1;
    for (const count of counts.values()) best = Math.max(best, count);
    if (best < 2) return error('#N/A');
    const modes: number[] = [];
    for (const [value, count] of counts) if (count === best) modes.push(value);
    return arrayFromMatrix(modes.length, 1, modes);
  }, true),
  spec('PERCENTRANK.INC', ['array', 'x', '[significance]'], 2, (args, ctx) => {
    if (args.length < 2 || args.length > 3) return error('#VALUE!');
    const values = collectOne(args[0]!, ctx);
    const target = num(args[1]!, ctx);
    const digits = optionalNum(args, 2, ctx, 3);
    if (isError(values)) return values;
    if (isError(target)) return target;
    if (isError(digits)) return digits;
    const significance = Math.trunc(digits);
    if (significance < 1) return error('#NUM!');
    return percentRank(values, target, significance, false);
  }),
  spec('PERCENTRANK.EXC', ['array', 'x', '[significance]'], 2, (args, ctx) => {
    if (args.length < 2 || args.length > 3) return error('#VALUE!');
    const values = collectOne(args[0]!, ctx);
    const target = num(args[1]!, ctx);
    const digits = optionalNum(args, 2, ctx, 3);
    if (isError(values)) return values;
    if (isError(target)) return target;
    if (isError(digits)) return digits;
    const significance = Math.trunc(digits);
    if (significance < 1) return error('#NUM!');
    return percentRank(values, target, significance, true);
  }),
  spec('COVARIANCE.P', ['array1', 'array2'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const pair = paired(args[0]!, args[1]!, ctx);
    if (isError(pair)) return pair;
    if (!pair.ys.length) return error('#DIV/0!');
    const meanY = meanOf(pair.ys);
    const meanX = meanOf(pair.xs);
    let sum = 0;
    for (let i = 0; i < pair.ys.length; i++) sum += (pair.ys[i]! - meanY) * (pair.xs[i]! - meanX);
    return out(sum / pair.ys.length);
  }),
  spec('PEARSON', ['array1', 'array2'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const pair = paired(args[0]!, args[1]!, ctx);
    if (isError(pair)) return pair;
    return correlation(pair.ys, pair.xs);
  }),
  spec('RSQ', ['known_ys', 'known_xs'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const pair = paired(args[0]!, args[1]!, ctx);
    if (isError(pair)) return pair;
    const value = correlation(pair.ys, pair.xs);
    return isError(value) || typeof value !== 'number' ? value : out(value * value);
  }),
  spec('STEYX', ['known_ys', 'known_xs'], 2, (args, ctx) => {
    if (args.length !== 2) return error('#VALUE!');
    const pair = paired(args[0]!, args[1]!, ctx);
    if (isError(pair)) return pair;
    const n = pair.ys.length;
    if (n < 3) return error('#DIV/0!');
    const meanY = meanOf(pair.ys);
    const meanX = meanOf(pair.xs);
    let xx = 0;
    let yy = 0;
    let xy = 0;
    for (let i = 0; i < n; i++) {
      const dx = pair.xs[i]! - meanX;
      const dy = pair.ys[i]! - meanY;
      xx += dx * dx;
      yy += dy * dy;
      xy += dx * dy;
    }
    if (xx === 0) return error('#DIV/0!');
    return out(Math.sqrt(Math.max(0, (yy - xy * xy / xx) / (n - 2))));
  }),
  spec('AVERAGEA', ['value1', '[value2]'], 1, (args, ctx) => adjustedAggregate(args, ctx, 'mean'), true),
  spec('MAXA', ['value1', '[value2]'], 1, (args, ctx) => adjustedAggregate(args, ctx, 'max'), true),
  spec('MINA', ['value1', '[value2]'], 1, (args, ctx) => adjustedAggregate(args, ctx, 'min'), true),
  spec('STDEVA', ['value1', '[value2]'], 1, (args, ctx) => adjustedAggregate(args, ctx, 'stdev'), true),
  spec('STDEVPA', ['value1', '[value2]'], 1, (args, ctx) => adjustedAggregate(args, ctx, 'stdevp'), true),
  spec('VARA', ['value1', '[value2]'], 1, (args, ctx) => adjustedAggregate(args, ctx, 'var'), true),
  spec('VARPA', ['value1', '[value2]'], 1, (args, ctx) => adjustedAggregate(args, ctx, 'varp'), true),
  spec('LINEST', ['known_ys', '[known_xs]', '[const]', '[stats]'], 1, (args, ctx) => {
    if (!args.length || args.length > 4) return error('#VALUE!');
    const design = regressionInputs(args, ctx, 1, 2, false);
    if (isError(design)) return design;
    const stats = args.length >= 4 ? flag(args[3]!, ctx, false) : false;
    if (isError(stats)) return stats;
    return regressionArray(design, stats, false);
  }),
  spec('LOGEST', ['known_ys', '[known_xs]', '[const]', '[stats]'], 1, (args, ctx) => {
    if (!args.length || args.length > 4) return error('#VALUE!');
    const design = regressionInputs(args, ctx, 1, 2, true);
    if (isError(design)) return design;
    const stats = args.length >= 4 ? flag(args[3]!, ctx, false) : false;
    if (isError(stats)) return stats;
    return regressionArray(design, stats, true);
  }),
  spec('TREND', ['known_ys', '[known_xs]', '[new_xs]', '[const]'], 1, (args, ctx) => {
    if (!args.length || args.length > 4) return error('#VALUE!');
    const design = regressionInputs(args, ctx, 1, 3, false);
    if (isError(design)) return design;
    if (args.length >= 3 && !isOmitted(ctx.evaluate(args[2]!))) {
      const rows = newPredictors(args[2]!, ctx, design.rows[0]!.length, design.columnResult);
      if (isError(rows)) return rows;
      return predictGrid(design, rows, false);
    }
    return predictGrid(design, undefined, false);
  }),
  spec('GROWTH', ['known_ys', '[known_xs]', '[new_xs]', '[const]'], 1, (args, ctx) => {
    if (!args.length || args.length > 4) return error('#VALUE!');
    const design = regressionInputs(args, ctx, 1, 3, true);
    if (isError(design)) return design;
    if (args.length >= 3 && !isOmitted(ctx.evaluate(args[2]!))) {
      const rows = newPredictors(args[2]!, ctx, design.rows[0]!.length, design.columnResult);
      if (isError(rows)) return rows;
      return predictGrid(design, rows, true);
    }
    return predictGrid(design, undefined, true);
  }),
  spec('FORECAST.ETS', ['target_date', 'values', 'timeline', '[seasonality]', '[data_completion]', '[aggregation]'], 3, (args, ctx) => {
    if (args.length < 3 || args.length > 6) return error('#VALUE!');
    const target = num(args[0]!, ctx);
    if (isError(target)) return target;
    const model = etsFrom(args[1]!, args[2]!, args[3], args[4], args[5], ctx);
    if (isError(model)) return model;
    const steps = etsSteps(model, target);
    if (isError(steps)) return steps;
    return out(forecastAt(model, steps));
  }),
  spec('FORECAST.ETS.CONFINT', ['target_date', 'values', 'timeline', '[confidence_level]', '[seasonality]', '[data_completion]', '[aggregation]'], 3, (args, ctx) => {
    if (args.length < 3 || args.length > 7) return error('#VALUE!');
    const target = num(args[0]!, ctx);
    const confidence = optionalNum(args, 3, ctx, 0.95);
    if (isError(target)) return target;
    if (isError(confidence)) return confidence;
    if (confidence < 0 || confidence >= 1) return error('#NUM!');
    const model = etsFrom(args[1]!, args[2]!, args[4], args[5], args[6], ctx);
    if (isError(model)) return model;
    const steps = etsSteps(model, target);
    if (isError(steps)) return steps;
    if (steps <= 0) return error('#NUM!');
    const mse = etsSumSquares(model.errors) / model.errors.length;
    const z = Math.abs(normSInv((1 + confidence) / 2));
    return out(z * Math.sqrt(mse * etsSpread(model, model.period > 1 ? model.period : 0, steps)));
  }),
  spec('FORECAST.ETS.SEASONALITY', ['values', 'timeline', '[data_completion]', '[aggregation]'], 2, (args, ctx) => {
    if (args.length < 2 || args.length > 4) return error('#VALUE!');
    const model = etsFrom(args[0]!, args[1]!, undefined, args[2], args[3], ctx);
    if (isError(model)) return model;
    return model.period;
  }),
  spec('FORECAST.ETS.STAT', ['values', 'timeline', 'statistic_type', '[seasonality]', '[data_completion]', '[aggregation]'], 3, (args, ctx) => {
    if (args.length < 3 || args.length > 6) return error('#VALUE!');
    const kind = num(args[2]!, ctx);
    if (isError(kind)) return kind;
    const statistic = Math.trunc(kind);
    if (statistic < 1 || statistic > 8) return error('#NUM!');
    const model = etsFrom(args[0]!, args[1]!, args[3], args[4], args[5], ctx);
    if (isError(model)) return model;
    if (statistic === 1) return model.alpha;
    if (statistic === 2) return model.beta;
    if (statistic === 3) return model.gamma;
    if (statistic === 8) return model.step;
    return out(metric(model, statistic));
  }),
];

function studentInvPositive(alpha: number, df: number): number {
  let lo = 0;
  let hi = 1;
  while (1 - studentCdf(hi, df) > alpha / 2) hi *= 2;
  for (let i = 0; i < 60; i++) {
    const mid = (lo + hi) / 2;
    if (1 - studentCdf(mid, df) > alpha / 2) lo = mid;
    else hi = mid;
  }
  return (lo + hi) / 2;
}

function paired(yExpr: FormulaExpression, xExpr: FormulaExpression, ctx: FunctionContext): { ys: number[]; xs: number[] } | FormulaError {
  const yItems = collectFlat(yExpr, ctx);
  const xItems = collectFlat(xExpr, ctx);
  if (isError(yItems)) return yItems;
  if (isError(xItems)) return xItems;
  if (yItems.length !== xItems.length) return error('#N/A');
  const ys: number[] = [];
  const xs: number[] = [];
  for (let i = 0; i < yItems.length; i++) {
    const y = cellNumber(yItems[i]!, ctx);
    const x = cellNumber(xItems[i]!, ctx);
    if (isError(y)) return y;
    if (isError(x)) return x;
    if (y === null || x === null) continue;
    ys.push(y);
    xs.push(x);
  }
  return { ys, xs };
}

function correlation(ys: readonly number[], xs: readonly number[]): Scalar {
  const n = ys.length;
  if (n < 2) return error('#DIV/0!');
  const meanY = meanOf(ys);
  const meanX = meanOf(xs);
  let xx = 0;
  let yy = 0;
  let xy = 0;
  for (let i = 0; i < n; i++) {
    const dx = xs[i]! - meanX;
    const dy = ys[i]! - meanY;
    xx += dx * dx;
    yy += dy * dy;
    xy += dx * dy;
  }
  if (xx === 0 || yy === 0) return error('#DIV/0!');
  return out(xy / Math.sqrt(xx * yy));
}

function adjustedAggregate(args: readonly FormulaExpression[], ctx: FunctionContext, kind: 'mean' | 'max' | 'min' | 'stdev' | 'stdevp' | 'var' | 'varp'): Scalar {
  if (!args.length) return error('#VALUE!');
  const values = collectAdjusted(args, ctx);
  if (isError(values)) return values;
  if (!values.length) return kind === 'max' || kind === 'min' ? 0 : error('#DIV/0!');
  if (kind === 'mean') return out(meanOf(values));
  if (kind === 'max') return out(Math.max(...values));
  if (kind === 'min') return out(Math.min(...values));
  const variance = kind === 'stdev' || kind === 'var' ? sampleVariance(values) : populationVariance(values);
  if (!Number.isFinite(variance)) return error('#DIV/0!');
  return out(kind === 'stdev' || kind === 'stdevp' ? Math.sqrt(variance) : variance);
}


