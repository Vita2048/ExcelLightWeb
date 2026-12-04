import type { FormulaExpression } from '../../core/formula-references';
import { getFunctionSpec, supportedFunctions } from '../formula-functions';
import {
  arrayFromMatrix, compare, error, finite, isArray, isError, isLambda, isOmitted, isRange,
  type FormulaArray, type FormulaError, type FormulaLambda, type FormulaValue, type Scalar,
} from '../formula-values';
import { aggregate, aggregateInputs } from './helpers';
import type { FunctionContext, FunctionSpec } from './types';

const ETA_LABELS: Readonly<Record<string, string>> = {
  SUM: 'Sum',
  PERCENTOF: 'PercentOf',
  AVERAGE: 'Average',
  MEDIAN: 'Median',
  COUNT: 'Count',
  COUNTA: 'CountA',
  MAX: 'Max',
  MIN: 'Min',
  PRODUCT: 'Product',
  ARRAYTOTEXT: 'ArrayToText',
  CONCAT: 'Concat',
  'STDEV.S': 'StdDev',
  'STDEV.P': 'StdDevp',
  'VAR.S': 'Var',
  'VAR.P': 'Varp',
  'MODE.SNGL': 'Mode',
};

interface AggSet {
  readonly fns: readonly FormulaLambda[];
  readonly vertical: boolean;
}

interface GNode {
  readonly display: Scalar;
  readonly path: readonly Scalar[];
  readonly rows: number[];
  readonly children: GNode[];
  readonly index: Map<string, GNode>;
}

interface ColSlot {
  readonly rows: readonly number[];
  readonly header: readonly Scalar[];
  readonly parentRows: readonly number[];
}

interface SortSpec {
  readonly directions: readonly number[];
  readonly order: readonly { readonly index: number; readonly desc: boolean }[];
  readonly valueIndex: number | undefined;
  readonly valueDesc: boolean;
}

function readInt(expr: FormulaExpression | undefined, ctx: FunctionContext): number | undefined | FormulaError {
  if (!expr) return undefined;
  const val = ctx.evaluate(expr);
  if (isOmitted(val)) return undefined;
  const scalar = ctx.scalar(val);
  if (isError(scalar)) return scalar;
  const n = ctx.number(scalar);
  if (Number.isNaN(n)) return error('#VALUE!');
  if (!Number.isFinite(n)) return error('#NUM!');
  return Math.trunc(n);
}

function loadArray(expr: FormulaExpression, ctx: FunctionContext): FormulaArray | FormulaError {
  const val = ctx.evaluate(expr, true);
  if (isError(val)) return val;
  if (!isArray(val) && !isRange(val)) return error('#VALUE!');
  const arr = ctx.arrayOf(val);
  if (!arr || arr.rows < 1 || arr.columns < 1) return error('#VALUE!');
  if (arr.rows * arr.columns > 100_000) return error('#NUM!');
  return arr;
}

function requiredArity(name: string): number | undefined {
  const spec = getFunctionSpec(name);
  if (!spec || !supportedFunctions.has(spec.name)) return undefined;
  let count = 0;
  for (const parameter of spec.signature[0]) {
    if (parameter.startsWith('[')) break;
    count++;
  }
  return count;
}

function etaLambda(name: string, arity: number, ctx: FunctionContext): FormulaLambda {
  const params = arity >= 2 ? ['V', 'T'] : arity === 1 ? ['V'] : [];
  return {
    kind: 'lambda',
    params,
    body: { kind: 'call', name, args: params.map(param => ({ kind: 'name', name: param })) },
    env: ctx.env,
  };
}

function resolveFn(expr: FormulaExpression, ctx: FunctionContext): FormulaLambda | FormulaError {
  if (expr.kind === 'name') {
    const evaluated = ctx.evaluate(expr, true);
    if (isLambda(evaluated)) return evaluated;
    if (!(isError(evaluated) && evaluated.value === '#NAME?')) {
      return isError(evaluated) ? evaluated : error('#VALUE!');
    }
    const arity = requiredArity(expr.name);
    if (arity === undefined) return error('#NAME?');
    return etaLambda(expr.name.toUpperCase(), arity, ctx);
  }
  const evaluated = ctx.evaluate(expr, true);
  if (isLambda(evaluated)) return evaluated;
  return isError(evaluated) ? evaluated : error('#VALUE!');
}

function resolveAggs(expr: FormulaExpression, ctx: FunctionContext): AggSet | FormulaError {
  if (expr.kind === 'call' && (expr.name === 'HSTACK' || expr.name === 'VSTACK')) {
    const vertical = expr.name === 'VSTACK';
    const fns: FormulaLambda[] = [];
    for (const arg of expr.args) {
      const part = resolveAggs(arg, ctx);
      if (isError(part)) return part;
      if (part.vertical !== vertical && part.fns.length > 1) return error('#VALUE!');
      fns.push(...part.fns);
    }
    if (!fns.length) return error('#VALUE!');
    return { fns, vertical };
  }
  const fn = resolveFn(expr, ctx);
  if (isError(fn)) return fn;
  return { fns: [fn], vertical: false };
}

function fnLabel(fn: FormulaLambda): string {
  const body = fn.body;
  if (body.kind !== 'call' || body.args.length !== fn.params.length) return '';
  for (let i = 0; i < fn.params.length; i++) {
    const arg = body.args[i];
    if (arg?.kind !== 'name' || arg.name.toUpperCase() !== fn.params[i]) return '';
  }
  return ETA_LABELS[body.name] ?? '';
}

function keyOf(scalar: Scalar): { id: string; display: Scalar } | FormulaError {
  if (isError(scalar)) return scalar;
  if (scalar === null || scalar === '') return { id: 'z', display: null };
  if (typeof scalar === 'number') {
    const n = scalar === 0 ? 0 : scalar;
    return { id: `n:${n}`, display: n };
  }
  if (typeof scalar === 'boolean') return { id: `b:${scalar ? 1 : 0}`, display: scalar };
  return { id: `t:${scalar.toUpperCase()}`, display: scalar };
}

function cmpScalar(a: Scalar, b: Scalar): number {
  if (isError(a) || isError(b)) {
    if (isError(a) && isError(b)) return 0;
    return isError(a) ? 1 : -1;
  }
  return compare(a, b);
}

function buildTree(fields: FormulaArray, included: readonly number[], keyCols: number): GNode | FormulaError {
  const root: GNode = { display: null, path: [], rows: [], children: [], index: new Map() };
  for (const row of included) {
    let node = root;
    node.rows.push(row);
    const path: Scalar[] = [];
    for (let col = 0; col < keyCols; col++) {
      const key = keyOf(fields.at(row, col));
      if (isError(key)) return key;
      path.push(key.display);
      let child = node.index.get(key.id);
      if (!child) {
        child = { display: key.display, path: path.slice(), rows: [], children: [], index: new Map() };
        node.index.set(key.id, child);
        node.children.push(child);
      }
      child.rows.push(row);
      node = child;
    }
  }
  return root;
}

function flattenLeaves(root: GNode, keyCols: number): void {
  const leaves: GNode[] = [];
  const walk = (node: GNode, level: number) => {
    if (level === keyCols) leaves.push(node);
    else for (const child of node.children) walk(child, level + 1);
  };
  walk(root, 0);
  root.children.length = 0;
  root.children.push(...leaves);
}

function headerNames(source: FormulaArray, consume: boolean): Scalar[] {
  const names: Scalar[] = [];
  for (let col = 0; col < source.columns; col++) {
    if (!consume) {
      names.push('');
      continue;
    }
    const cell = source.at(0, col);
    names.push(typeof cell === 'string' ? cell : '');
  }
  return names;
}

function detectHeaders(values: FormulaArray): boolean {
  if (values.rows < 2) return false;
  const first = values.at(0, 0);
  const second = values.at(1, 0);
  return typeof first === 'string' && first !== '' && typeof second === 'number';
}

function includedRows(
  filter: FormulaExpression | undefined,
  ctx: FunctionContext,
  height: number,
  consumeHeader: boolean,
): number[] | FormulaError {
  const keep = new Array<boolean>(height).fill(true);
  if (filter) {
    const val = ctx.evaluate(filter, true);
    if (isError(val)) return val;
    if (!isOmitted(val)) {
      const arr = ctx.arrayOf(val);
      if (!arr) return error('#VALUE!');
      const vertical = arr.columns === 1;
      const horizontal = arr.rows === 1;
      const length = vertical ? arr.rows : horizontal ? arr.columns : -1;
      if (length !== height) return error('#VALUE!');
      const start = consumeHeader ? 1 : 0;
      for (let i = start; i < height; i++) {
        const cell = vertical ? arr.at(i, 0) : arr.at(0, i);
        if (isError(cell)) return cell;
        if (cell === null || cell === '' || cell === false || cell === 0) keep[i] = false;
        else if (cell === true || typeof cell === 'number') keep[i] = true;
        else return error('#VALUE!');
      }
    }
  }
  const rows: number[] = [];
  for (let i = consumeHeader ? 1 : 0; i < height; i++) if (keep[i]) rows.push(i);
  if (!rows.length) return error('#CALC!');
  return rows;
}

function parseSort(expr: FormulaExpression | undefined, ctx: FunctionContext, keyCols: number, totalCols: number, labelOffset = 0): SortSpec | FormulaError {
  const directions = new Array<number>(keyCols).fill(1);
  const defaultOrder = Array.from({ length: keyCols }, (_, index) => ({ index, desc: false }));
  if (!expr) return { directions, order: defaultOrder, valueIndex: undefined, valueDesc: false };
  const val = ctx.evaluate(expr, true);
  if (isError(val)) return val;
  if (isOmitted(val)) return { directions, order: defaultOrder, valueIndex: undefined, valueDesc: false };
  const arr = ctx.arrayOf(val);
  const scalars: Scalar[] = [];
  if (arr && (arr.rows > 1 || arr.columns > 1 || arr.rows * arr.columns > 1)) {
    if (arr.rows > 1 && arr.columns > 1) return error('#VALUE!');
    const count = arr.rows * arr.columns;
    for (let i = 0; i < count; i++) scalars.push(arr.at(Math.floor(i / arr.columns), i % arr.columns));
  } else {
    const scalar = ctx.scalar(val);
    if (isError(scalar)) return scalar;
    scalars.push(scalar);
  }
  if (!scalars.length) return error('#VALUE!');
  const indexes: { index: number; desc: boolean }[] = [];
  for (const scalar of scalars) {
    if (isError(scalar)) return scalar;
    if (typeof scalar !== 'number' || !Number.isFinite(scalar)) return error('#VALUE!');
    const index = Math.trunc(scalar);
    if (index === 0 || Math.abs(index) > totalCols) return error('#VALUE!');
    indexes.push({ index: Math.abs(index) - 1, desc: index < 0 });
  }
  const valueStart = keyCols + labelOffset;
  if (indexes.some(item => item.index >= keyCols && item.index < valueStart)) return error('#VALUE!');
  if (indexes.length > 1 && indexes.some(item => item.index >= valueStart)) return error('#VALUE!');
  const value = indexes.find(item => item.index >= valueStart);
  if (value) return { directions, order: defaultOrder, valueIndex: value.index - valueStart, valueDesc: value.desc };
  const seen = new Set<number>();
  const order: { index: number; desc: boolean }[] = [];
  for (const item of indexes) {
    directions[item.index] = item.desc ? -1 : 1;
    if (!seen.has(item.index)) {
      seen.add(item.index);
      order.push(item);
    }
  }
  for (let col = 0; col < keyCols; col++) {
    if (!seen.has(col)) order.push({ index: col, desc: false });
  }
  return { directions, order, valueIndex: undefined, valueDesc: false };
}

function columnArray(source: FormulaArray, indexes: readonly number[], column: number): FormulaArray {
  return {
    kind: 'array',
    rows: indexes.length,
    columns: 1,
    at: row => source.at(indexes[row] ?? 0, column),
  };
}

function callAgg(fn: FormulaLambda, subset: FormulaArray, context: FormulaArray, ctx: FunctionContext): Scalar[] | FormulaError {
  if (fn.params.length !== 1 && fn.params.length !== 2) return error('#VALUE!');
  const args = fn.params.length === 1 ? [subset] : [subset, context];
  const result = ctx.invokeLambda(fn, args);
  if (isLambda(result) || isOmitted(result)) return error('#CALC!');
  if (isError(result)) return [result];
  if (isRange(result)) {
    const arr = ctx.arrayOf(result);
    if (!arr) return error('#VALUE!');
    return rowOf(arr);
  }
  if (isArray(result)) return rowOf(result);
  return [ctx.scalar(result)];
}

function rowOf(arr: FormulaArray): Scalar[] | FormulaError {
  if (arr.rows > 1) return error('#CALC!');
  const cells: Scalar[] = [];
  for (let col = 0; col < arr.columns; col++) cells.push(arr.at(0, col));
  return cells.length ? cells : [null];
}

function intersect(left: readonly number[], right: readonly number[]): number[] {
  if (!left.length || !right.length) return [];
  const [small, large] = left.length <= right.length ? [left, right] : [right, left];
  const keys = new Set(small);
  const out: number[] = [];
  for (const row of large) if (keys.has(row)) out.push(row);
  return out;
}

function matrix(lines: readonly (readonly Scalar[])[]): FormulaValue {
  if (!lines.length || !lines[0]?.length) return error('#CALC!');
  const columns = lines[0].length;
  if (lines.length * columns > 100_000) return error('#NUM!');
  const cells: Scalar[] = [];
  for (const line of lines) {
    if (line.length !== columns) return error('#CALC!');
    cells.push(...line);
  }
  return arrayFromMatrix(lines.length, columns, cells);
}

interface GroupOptions {
  readonly consume: boolean;
  readonly showNames: boolean;
  readonly depth: number;
  readonly sort: SortSpec;
  readonly flat: boolean;
  readonly relativeTo: number;
}

function resolveOptions(
  values: FormulaArray,
  keyCols: number,
  nameLevels: number,
  fieldExpr: FormulaExpression | undefined,
  depthExpr: FormulaExpression | undefined,
  relationExpr: FormulaExpression | undefined,
  ctx: FunctionContext,
  pivot: boolean,
): GroupOptions | FormulaError {
  const field = readInt(fieldExpr, ctx);
  if (isError(field)) return field;
  let consume = false;
  let showNames = false;
  if (field === undefined) consume = detectHeaders(values);
  else if (field < 0 || field > 3) return error('#VALUE!');
  else if (field === 1) consume = true;
  else if (field === 2) showNames = true;
  else if (field === 3) {
    consume = true;
    showNames = true;
  }
  if (field === undefined) showNames = consume && nameLevels > 1;
  const relation = readInt(relationExpr, ctx);
  if (isError(relation)) return relation;
  if (relation !== undefined && relation !== 0 && relation !== 1) return error('#VALUE!');
  const flat = !pivot && relation === 1;
  const depthRaw = readInt(depthExpr, ctx);
  if (isError(depthRaw)) return depthRaw;
  const depth = depthRaw === undefined ? (flat ? 1 : keyCols) : depthRaw;
  if (Math.abs(depth) > keyCols) return error('#VALUE!');
  return {
    consume,
    showNames,
    depth,
    sort: {
      directions: new Array<number>(keyCols).fill(1),
      order: Array.from({ length: keyCols }, (_, index) => ({ index, desc: false })),
      valueIndex: undefined,
      valueDesc: false,
    },
    flat,
    relativeTo: 0,
  };
}

export const groupingFunctions: readonly FunctionSpec[] = [
  {
    name: 'PERCENTOF',
    category: 'math',
    minArgs: 2,
    maxArgs: 2,
    signature: [['subset', 'total']],
    evaluate(args, ctx): Scalar {
      if (args.length !== 2) return error('#VALUE!');
      const part = aggregate(9, aggregateInputs([args[0]!], ctx, 9));
      if (isError(part) || typeof part !== 'number') return isError(part) ? part : error('#VALUE!');
      const whole = aggregate(9, aggregateInputs([args[1]!], ctx, 9));
      if (isError(whole) || typeof whole !== 'number') return isError(whole) ? whole : error('#VALUE!');
      if (whole === 0) return error('#DIV/0!');
      const ratio = finite(part / whole);
      return ratio;
    },
  },
  {
    name: 'TRIMRANGE',
    category: 'lookup',
    minArgs: 1,
    maxArgs: 3,
    signature: [['range', '[trim_rows]', '[trim_cols]']],
    evaluate(args, ctx): FormulaValue {
      if (args.length < 1 || args.length > 3) return error('#VALUE!');
      const source = loadArray(args[0]!, ctx);
      if (isError(source)) return source;
      const rows = readInt(args[1], ctx);
      if (isError(rows)) return rows;
      const cols = readInt(args[2], ctx);
      if (isError(cols)) return cols;
      const rowMode = rows ?? 3;
      const colMode = cols ?? 3;
      if (rowMode < 0 || rowMode > 3 || colMode < 0 || colMode > 3) return error('#VALUE!');
      const blankRow = (row: number) => {
        for (let col = 0; col < source.columns; col++) {
          const cell = source.at(row, col);
          if (cell !== null && cell !== '') return false;
        }
        return true;
      };
      const blankCol = (col: number) => {
        for (let row = 0; row < source.rows; row++) {
          const cell = source.at(row, col);
          if (cell !== null && cell !== '') return false;
        }
        return true;
      };
      let top = 0;
      let bottom = source.rows - 1;
      let left = 0;
      let right = source.columns - 1;
      if (rowMode === 1 || rowMode === 3) while (top <= bottom && blankRow(top)) top++;
      if (rowMode === 2 || rowMode === 3) while (bottom >= top && blankRow(bottom)) bottom--;
      if (colMode === 1 || colMode === 3) while (left <= right && blankCol(left)) left++;
      if (colMode === 2 || colMode === 3) while (right >= left && blankCol(right)) right--;
      if (top > bottom || left > right) return error('#CALC!');
      const height = bottom - top + 1;
      const width = right - left + 1;
      if (height * width > 100_000) return error('#NUM!');
      const cells: Scalar[] = [];
      for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) cells.push(source.at(row, col));
      return arrayFromMatrix(height, width, cells);
    },
  },
  {
    name: 'GROUPBY',
    category: 'lookup',
    minArgs: 3,
    maxArgs: 8,
    signature: [['row_fields', 'values', 'function', '[field_headers]', '[total_depth]', '[sort_order]', '[filter_array]', '[field_relationship]']],
    evaluate(args, ctx): FormulaValue {
      if (args.length < 3 || args.length > 8) return error('#VALUE!');
      const rows = loadArray(args[0]!, ctx);
      if (isError(rows)) return rows;
      const values = loadArray(args[1]!, ctx);
      if (isError(values)) return values;
      if (rows.rows !== values.rows) return error('#VALUE!');
      const aggs = resolveAggs(args[2]!, ctx);
      if (isError(aggs)) return aggs;
      const options = resolveOptions(values, rows.columns, rows.columns, args[3], args[4], args[7], ctx, false);
      if (isError(options)) return options;
      return layoutGrouped(rows, undefined, values, aggs, options, args[5], args[6], ctx);
    },
  },
  {
    name: 'PIVOTBY',
    category: 'lookup',
    minArgs: 4,
    maxArgs: 11,
    signature: [['row_fields', 'col_fields', 'values', 'function', '[field_headers]', '[row_total_depth]', '[row_sort_order]', '[col_total_depth]', '[col_sort_order]', '[filter_array]', '[relative_to]']],
    evaluate(args, ctx): FormulaValue {
      if (args.length < 4 || args.length > 11) return error('#VALUE!');
      const rows = loadArray(args[0]!, ctx);
      if (isError(rows)) return rows;
      const cols = loadArray(args[1]!, ctx);
      if (isError(cols)) return cols;
      const values = loadArray(args[2]!, ctx);
      if (isError(values)) return values;
      if (rows.rows !== values.rows || cols.rows !== values.rows) return error('#VALUE!');
      const aggs = resolveAggs(args[3]!, ctx);
      if (isError(aggs)) return aggs;
      const relative = readInt(args[10], ctx);
      if (isError(relative)) return relative;
      if (relative !== undefined && (relative < 0 || relative > 4)) return error('#VALUE!');
      const rowOptions = resolveOptions(values, rows.columns, Math.max(rows.columns, cols.columns), args[4], args[5], undefined, ctx, true);
      if (isError(rowOptions)) return rowOptions;
      const colDepth = readInt(args[7], ctx);
      if (isError(colDepth)) return colDepth;
      const colSort = parseSort(args[8], ctx, cols.columns, cols.columns);
      if (isError(colSort)) return colSort;
      const depth = colDepth === undefined ? cols.columns : colDepth;
      if (Math.abs(depth) > cols.columns) return error('#VALUE!');
      const options: GroupOptions = { ...rowOptions, relativeTo: relative ?? 0 };
      return layoutGrouped(rows, { fields: cols, depth, sort: colSort }, values, aggs, options, args[6], args[9], ctx);
    },
  },
];

function layoutGrouped(
  rowFields: FormulaArray,
  columns: { fields: FormulaArray; depth: number; sort: SortSpec } | undefined,
  values: FormulaArray,
  aggs: AggSet,
  options: GroupOptions,
  sortExpr: FormulaExpression | undefined,
  filter: FormulaExpression | undefined,
  ctx: FunctionContext,
): FormulaValue {
  const included = includedRows(filter, ctx, rowFields.rows, options.consume);
  if (isError(included)) return included;
  const dataRows: readonly number[] = included;
  const rowTree = buildTree(rowFields, dataRows, rowFields.columns);
  if (isError(rowTree)) return rowTree;
  const groupedRows: GNode = rowTree;
  if (options.flat) flattenLeaves(groupedRows, rowFields.columns);
  const colTree = columns ? buildTree(columns.fields, dataRows, columns.fields.columns) : undefined;
  if (colTree && isError(colTree)) return colTree;
  const columnTree: GNode | undefined = colTree;

  const widths = aggs.fns.map(() => -1);
  const vertical = aggs.vertical && aggs.fns.length > 1;
  const valueCols = values.columns;

  function aggregateVector(subsetRows: readonly number[], contextRows: readonly number[]): Scalar[] | FormulaError {
    const out: Scalar[] = [];
    for (let valueCol = 0; valueCol < valueCols; valueCol++) {
      const subset = columnArray(values, subsetRows, valueCol);
      const context = columnArray(values, contextRows, valueCol);
      for (let fnIndex = 0; fnIndex < aggs.fns.length; fnIndex++) {
        const piece = callAgg(aggs.fns[fnIndex]!, subset, context, ctx);
        if (isError(piece)) return piece;
        if (widths[fnIndex] === -1) widths[fnIndex] = piece.length;
        else if (piece.length !== widths[fnIndex]) return error('#CALC!');
        out.push(...piece);
      }
    }
    return out;
  }

  const probe = aggregateVector(dataRows, dataRows);
  if (isError(probe)) return probe;
  const perIntersection = probe.length;
  if (!columns) {
    const rowSort = vertical
      ? parseSort(sortExpr, ctx, rowFields.columns, rowFields.columns + 1 + valueCols * (widths[0] ?? 1), 1)
      : parseSort(sortExpr, ctx, rowFields.columns, rowFields.columns + perIntersection);
    if (isError(rowSort)) return rowSort;
    options = { ...options, sort: rowSort };
  }
  const rowNames = headerNames(rowFields, options.consume);
  const valueNames = headerNames(values, options.consume);
  const multi = aggs.fns.length > 1;
  const nameHeader = options.showNames;

  function sliceFn(vector: readonly Scalar[], fnIndex: number): Scalar[] {
    const out: Scalar[] = [];
    let pos = 0;
    for (let valueCol = 0; valueCol < valueCols; valueCol++) {
      for (let index = 0; index < aggs.fns.length; index++) {
        const width = widths[index] ?? 1;
        if (index === fnIndex) out.push(...vector.slice(pos, pos + width));
        pos += width;
      }
    }
    return out;
  }

  function sortChildren(node: GNode, level: number, sort: SortSpec, scalarAt: (child: GNode) => Scalar): GNode[] {
    const children = node.children.slice();
    children.sort((a, b) => {
      if (sort.valueIndex !== undefined) {
        const diff = cmpScalar(scalarAt(a), scalarAt(b));
        if (diff !== 0) return sort.valueDesc ? -diff : diff;
        return cmpScalar(a.display, b.display);
      }
      return cmpScalar(a.display, b.display) * (sort.directions[level] ?? 1);
    });
    return children;
  }

  if (!columns) {
    const cache = new Map<GNode, Scalar[]>();
    const fill = (node: GNode): FormulaError | undefined => {
      const vector = aggregateVector(node.rows, dataRows);
      if (isError(vector)) return vector;
      cache.set(node, vector);
      for (const child of node.children) {
        const failed = fill(child);
        if (failed) return failed;
      }
      return undefined;
    };
    const failed = fill(groupedRows);
    if (failed) return failed;
    const lines: Scalar[][] = [];
    const atTop = options.depth < 0;
    const absDepth = Math.abs(options.depth);

    function emitKeys(keys: readonly Scalar[], vector: readonly Scalar[], label?: string): void {
      if (!vertical) {
        lines.push([...keys, ...vector]);
        return;
      }
      for (let fnIndex = 0; fnIndex < aggs.fns.length; fnIndex++) {
        lines.push([...keys, label === undefined ? fnLabel(aggs.fns[fnIndex]!) : label, ...sliceFn(vector, fnIndex)]);
      }
    }

    function detailKeys(node: GNode): Scalar[] {
      const keys: Scalar[] = [];
      for (let col = 0; col < rowFields.columns; col++) keys.push(node.path[col] ?? null);
      return keys;
    }

    function totalKeys(node: GNode, level: number): Scalar[] {
      const keys: Scalar[] = [];
      for (let col = 0; col < rowFields.columns; col++) {
        if (level === 0) keys.push(col === 0 ? 'Total' : null);
        else if (col < level) keys.push(node.path[col] ?? null);
        else if (col === level) keys.push('Total');
        else keys.push(null);
      }
      return keys;
    }

    const sortValue = (vector: readonly Scalar[]): Scalar => {
      if (options.sort.valueIndex === undefined) return null;
      const view = vertical ? sliceFn(vector, 0) : vector;
      return view[options.sort.valueIndex] ?? null;
    };

    function emitNode(node: GNode, level: number): void {
      const vector = cache.get(node) ?? [];
      if (options.flat) {
        const leaves = groupedRows.children.slice().sort((a: GNode, b: GNode) => {
          if (options.sort.valueIndex !== undefined) {
            const diff = cmpScalar(sortValue(cache.get(a) ?? []), sortValue(cache.get(b) ?? []));
            if (diff !== 0) return options.sort.valueDesc ? -diff : diff;
          }
          for (const item of options.sort.order) {
            const diff = cmpScalar(a.path[item.index] ?? null, b.path[item.index] ?? null) * (item.desc ? -1 : 1);
            if (diff !== 0) return diff;
          }
          return 0;
        });
        if (atTop && absDepth >= 1) emitKeys(totalKeys(groupedRows, 0), cache.get(groupedRows) ?? []);
        for (const leaf of leaves) emitKeys(detailKeys(leaf), cache.get(leaf) ?? []);
        if (!atTop && absDepth >= 1) emitKeys(totalKeys(groupedRows, 0), cache.get(groupedRows) ?? []);
        return;
      }
      if (level === rowFields.columns) {
        emitKeys(detailKeys(node), vector);
        return;
      }
      if (atTop && level < absDepth) emitKeys(totalKeys(node, level), vector);
      const children = sortChildren(node, level, options.sort, child => {
        if (options.sort.valueIndex === undefined) return child.display;
        return sortValue(cache.get(child) ?? []);
      });
      for (const child of children) emitNode(child, level + 1);
      if (!atTop && level < absDepth) emitKeys(totalKeys(node, level), vector);
    }

    if (nameHeader || multi) {
      const header: Scalar[] = [];
      for (let col = 0; col < rowFields.columns; col++) header.push(nameHeader ? rowNames[col] ?? '' : '');
      if (vertical) header.push('');
      if (!vertical) {
        let pos = 0;
        for (let valueCol = 0; valueCol < valueCols; valueCol++) {
          for (let fnIndex = 0; fnIndex < aggs.fns.length; fnIndex++) {
            const width = widths[fnIndex] ?? 1;
            for (let offset = 0; offset < width; offset++) {
              if (offset > 0) header.push(null);
              else if (!multi && nameHeader) header.push(valueNames[valueCol] ?? '');
              else {
                const rawName = valueNames[valueCol];
                const valueName = typeof rawName === 'string' ? rawName : '';
                const label = fnLabel(aggs.fns[fnIndex]!);
                const caption = multi && valueCols > 1 && valueName && label ? `${valueName} ${label}` : multi ? label : valueName;
                header.push(caption);
              }
              pos++;
            }
          }
        }
        void pos;
      } else {
        for (let valueCol = 0; valueCol < valueCols; valueCol++) {
          const width = widths[0] ?? 1;
          for (let offset = 0; offset < width; offset++) header.push(offset === 0 ? valueNames[valueCol] ?? '' : null);
        }
      }
      lines.push(header);
    }
    emitNode(groupedRows, 0);
    return matrix(lines);
  }

  if (!columns || !columnTree) return error('#VALUE!');
  const columnAxis = columns;
  const colFields = columnAxis.fields;
  const slots: ColSlot[] = [];
  const colAtTop = columnAxis.depth < 0;
  const colAbs = Math.abs(columnAxis.depth);
  function walkCols(node: GNode, level: number, parentRows: readonly number[]): void {
    if (level === colFields.columns) {
      slots.push({ rows: node.rows, header: node.path, parentRows });
      return;
    }
    const children = sortChildren(node, level, columnAxis.sort, child => child.display);
    const pushTotal = () => {
      const header: Scalar[] = [];
      for (let col = 0; col < colFields.columns; col++) {
        if (level === 0) header.push(col === 0 ? 'Total' : null);
        else if (col < level) header.push(node.path[col] ?? null);
        else if (col === level) header.push('Total');
        else header.push(null);
      }
      slots.push({ rows: node.rows, header, parentRows: level === 0 ? dataRows : parentRows });
    };
    if (colAtTop && level < colAbs) pushTotal();
    for (const child of children) walkCols(child, level + 1, node.rows);
    if (!colAtTop && level < colAbs) pushTotal();
  }
  walkCols(columnTree, 0, dataRows);
  const slotSpan = vertical ? valueCols * (widths[0] ?? 1) : perIntersection;
  const pivotSort = vertical
    ? parseSort(sortExpr, ctx, rowFields.columns, rowFields.columns + 1 + Math.max(slots.length, 1) * slotSpan, 1)
    : parseSort(sortExpr, ctx, rowFields.columns, rowFields.columns + Math.max(slots.length, 1) * perIntersection);
  if (isError(pivotSort)) return pivotSort;
  options = { ...options, sort: pivotSort };

  function contextRows(rowRows: readonly number[], parentRows: readonly number[], slot: ColSlot): readonly number[] {
    switch (options.relativeTo) {
      case 1: return rowRows;
      case 2: return dataRows;
      case 3: return intersect(rowRows, slot.parentRows);
      case 4: return intersect(parentRows, slot.rows);
      default: return slot.rows;
    }
  }

  function pivotVector(rowRows: readonly number[], parentRows: readonly number[]): Scalar[] | FormulaError {
    const out: Scalar[] = [];
    for (const slot of slots) {
      const vector = aggregateVector(intersect(rowRows, slot.rows), contextRows(rowRows, parentRows, slot));
      if (isError(vector)) return vector;
      out.push(...vector);
    }
    return out;
  }

  const lines: Scalar[][] = [];
  const corner = rowFields.columns + (vertical ? 1 : 0);
  const headerRows = colFields.columns + (!vertical && multi ? 1 : 0);
  for (let headerRow = 0; headerRow < headerRows; headerRow++) {
    const line: Scalar[] = new Array<Scalar>(corner).fill(null);
    if (headerRow === headerRows - 1 && nameHeader) {
      for (let col = 0; col < rowFields.columns; col++) line[col] = rowNames[col] ?? '';
    }
    for (const slot of slots) {
      if (headerRow < colFields.columns) {
        const label = slot.header[headerRow] ?? null;
        for (let offset = 0; offset < slotSpan; offset++) line.push(label);
      } else {
        for (let valueCol = 0; valueCol < valueCols; valueCol++) {
          for (let fnIndex = 0; fnIndex < aggs.fns.length; fnIndex++) {
            const width = widths[fnIndex] ?? 1;
            for (let offset = 0; offset < width; offset++) {
              line.push(offset === 0 ? fnLabel(aggs.fns[fnIndex]!) : null);
            }
          }
        }
      }
    }
    lines.push(line);
  }

  const atTop = options.depth < 0;
  const absDepth = Math.abs(options.depth);
  function emitPivot(node: GNode, level: number, parentRows: readonly number[]): FormulaError | undefined {
    if (options.flat) return error('#VALUE!');
    const write = (keys: readonly Scalar[], rowRows: readonly number[], parents: readonly number[]) => {
      const vector = pivotVector(rowRows, parents);
      if (isError(vector)) return vector;
      if (!vertical) {
        lines.push([...keys, ...vector]);
        return undefined;
      }
      for (let fnIndex = 0; fnIndex < aggs.fns.length; fnIndex++) {
        const piece: Scalar[] = [];
        const stride = perIntersection / aggs.fns.length;
        for (let slot = 0; slot < slots.length; slot++) {
          piece.push(...sliceFn(vector.slice(slot * perIntersection, (slot + 1) * perIntersection), fnIndex));
        }
        void stride;
        lines.push([...keys, fnLabel(aggs.fns[fnIndex]!), ...piece]);
      }
      return undefined;
    };
    if (level === rowFields.columns) return write(node.path.slice(), node.rows, parentRows) ?? undefined;
    const keys = (lvl: number): Scalar[] => {
      const out: Scalar[] = [];
      for (let col = 0; col < rowFields.columns; col++) {
        if (lvl === 0) out.push(col === 0 ? 'Total' : null);
        else if (col < lvl) out.push(node.path[col] ?? null);
        else if (col === lvl) out.push('Total');
        else out.push(null);
      }
      return out;
    };
    if (atTop && level < absDepth) {
      const failed = write(keys(level), node.rows, parentRows);
      if (isError(failed)) return failed;
    }
    const children = sortChildren(node, level, options.sort, child => {
      if (options.sort.valueIndex === undefined) return child.display;
      const vector = pivotVector(child.rows, node.rows);
      if (isError(vector)) return vector;
      if (!vertical) return vector[options.sort.valueIndex] ?? null;
      const piece: Scalar[] = [];
      for (let slot = 0; slot < slots.length; slot++) {
        piece.push(...sliceFn(vector.slice(slot * perIntersection, (slot + 1) * perIntersection), 0));
      }
      return piece[options.sort.valueIndex] ?? null;
    });
    for (const child of children) {
      const failed = emitPivot(child, level + 1, node.rows);
      if (failed) return failed;
    }
    if (!atTop && level < absDepth) {
      const failed = write(keys(level), node.rows, parentRows);
      if (isError(failed)) return failed;
    }
    return undefined;
  }
  const failed = emitPivot(groupedRows, 0, dataRows);
  if (failed) return failed;
  return matrix(lines);
}
