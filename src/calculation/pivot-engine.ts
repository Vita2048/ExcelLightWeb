import { formatCellValue, formatNumber } from '../core/formats/cell-format';
import { resolvePivotStylePalette } from '../core/pivot-style';
import { dateMatchesTimelineRange, isDateNumberFormat, parsePivotDateValue } from '../core/timeline';
import {
  defaultPivotValueLabel,
  type PivotAggregation,
  type PivotAxisField,
  type PivotCalculatedField,
  type PivotFieldGroup,
  type PivotLabelFilter,
  type PivotShowValuesAs,
  type PivotSource,
  type PivotSourceArea,
  type PivotTableDocument,
  type PivotValueField,
  type PivotValueFilter,
} from '../core/pivot';
import {
  cellKey,
  findCell,
  type CellCache,
  type CellContent,
  type CellDocument,
  type CellReference,
  type CellStyle,
  type DocumentId,
  type WorkbookDocument,
} from '../core/workbook';

export type PivotScalar = string | number | boolean | null | Extract<CellCache, { kind: 'error' }>;
export type PivotRecord = Readonly<Record<string, PivotScalar>>;

export interface PivotToggleOverlay {
  readonly row: number;
  readonly column: number;
  readonly key: string;
  readonly collapsed: boolean;
  readonly label: string;
  readonly level: number;
}

export interface PivotFilterOverlay {
  readonly row: number;
  readonly column: number;
  readonly kind: 'reportFilter' | 'rowLabel' | 'colLabel';
  readonly fieldNames: readonly string[];
  readonly active: boolean;
  readonly sort?: 'asc' | 'desc';
  readonly label: string;
}

export interface PivotTooltipOverlay {
  readonly row: number;
  readonly column: number;
  readonly title: string;
  readonly valueText: string;
  readonly rowLabel?: string;
  readonly colLabel?: string;
}

export interface PivotInteractiveOverlay {
  readonly pivotId: DocumentId;
  readonly toggles: readonly PivotToggleOverlay[];
  readonly filters: readonly PivotFilterOverlay[];
  readonly tooltips?: readonly PivotTooltipOverlay[];
}

export interface ActivePivotFieldInfo {
  readonly displayName: string;
  readonly fieldName: string;
  readonly area: 'filters' | 'columns' | 'rows' | 'values';
  readonly axisField?: PivotAxisField;
  readonly valueField?: PivotValueField;
  readonly canExpandCollapse: boolean;
}

export interface PivotCellOutput {
  readonly rowOffset: number;
  readonly colOffset: number;
  readonly content: CellContent;
  readonly cache?: CellCache;
  readonly style?: CellStyle;
  readonly role: 'filter' | 'header' | 'rowLabel' | 'colLabel' | 'data' | 'subtotal' | 'grandTotal' | 'blank';
  readonly indent?: number;
  readonly collapsibleKey?: string;
  readonly collapsed?: boolean;
  readonly fieldName?: string;
  readonly valueFieldId?: string;
  readonly formatKey?: string;
  readonly tooltip?: {
    readonly title: string;
    readonly rowLabel?: string;
    readonly colLabel?: string;
  };
}

export interface PivotMergeRange {
  readonly rowOffset: number;
  readonly colOffset: number;
  readonly rows: number;
  readonly columns: number;
}

export interface PivotEvaluationOptions {
  readonly customSortLists?: readonly (readonly string[])[];
}

export interface PivotEvaluationResult {
  readonly rows: number;
  readonly columns: number;
  readonly cells: readonly PivotCellOutput[];
  readonly merges?: readonly PivotMergeRange[];
  readonly fields: readonly string[];
  readonly recordCount: number;
}

interface ItemEntry {
  readonly label: string;
  readonly displayLabel: string;
  readonly raw: PivotScalar;
}

interface AxisNode {
  readonly level: number;
  readonly fieldName: string;
  readonly item: ItemEntry;
  readonly key: string;
  readonly parentKey: string;
  readonly records: readonly PivotRecord[];
  readonly children: readonly AxisNode[];
  readonly subtotal: 'automatic' | 'none';
  readonly valueIndex?: number;
}

interface AxisLine {
  readonly kind: 'item' | 'subtotal' | 'grandTotal';
  readonly node?: AxisNode;
  readonly path: readonly AxisNode[];
  readonly valueIndex: number;
  readonly label: string;
  readonly level: number;
  readonly hasChildren: boolean;
  readonly collapsed: boolean;
  readonly collapsibleKey?: string;
  readonly records: readonly PivotRecord[];
}

function readCellScalar(cell: CellDocument | undefined): PivotScalar {
  if (!cell) return null;
  switch (cell.content.kind) {
    case 'blank':
      return cell.spillKind === 'formula' && cell.cache ? cell.cache.kind === 'error' ? cell.cache : cell.cache.value : null;
    case 'number':
    case 'text':
    case 'boolean':
      return cell.content.value;
    case 'formula':
      return cell.cache ? (cell.cache.kind === 'error' ? cell.cache : cell.cache.value) : null;
    case 'python': {
      const val = cell.content.block?.hasResult ? cell.content.block.lastValue : undefined;
      return val ? (val.kind === 'error' ? val : val.value) : null;
    }
  }
}

export function formatPivotItemLabel(value: PivotScalar, numberFormat?: string, date1904 = false): string {
  if (value === null) return '(blank)';
  if (typeof value === 'object') return value.value;
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'string') return value === '' ? '(blank)' : value;
  if (numberFormat && isDateNumberFormat(numberFormat)) {
    return formatNumber(value, numberFormat, undefined, date1904 ? '1904' : '1900').text;
  }
  return String(value);
}

const calendarCustomLists: readonly (readonly string[])[] = [
  ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'],
  ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'],
  ['qtr1', 'qtr2', 'qtr3', 'qtr4'],
  ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'],
  ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'],
];

export function comparePivotLabels(
  leftLabel: string,
  rightLabel: string,
  useCustomLists = true,
  customSortLists?: readonly (readonly string[])[],
): number {
  if (useCustomLists) {
    const leftLower = leftLabel.toLowerCase();
    const rightLower = rightLabel.toLowerCase();
    const allLists = customSortLists?.length
      ? [...calendarCustomLists, ...customSortLists.map(l => l.map(item => item.toLowerCase()))]
      : calendarCustomLists;
    for (const list of allLists) {
      const li = list.indexOf(leftLower);
      const ri = list.indexOf(rightLower);
      if (li >= 0 && ri >= 0) return li - ri;
    }
  }
  return leftLabel.localeCompare(rightLabel, undefined, { numeric: true, sensitivity: 'base' });
}

function compareScalars(
  left: PivotScalar,
  right: PivotScalar,
  useCustomLists = true,
  customSortLists?: readonly (readonly string[])[],
): number {
  if (left === null && right === null) return 0;
  if (left === null) return 1;
  if (right === null) return -1;
  if (typeof left === 'number' && typeof right === 'number') return left - right;
  if (typeof left === 'boolean' && typeof right === 'boolean') return Number(left) - Number(right);
  return comparePivotLabels(
    formatPivotItemLabel(left),
    formatPivotItemLabel(right),
    useCustomLists,
    customSortLists,
  );
}

export function resolvePivotSourceExtent(document: WorkbookDocument, source: PivotSource): PivotSourceArea | undefined {
  if (source.kind === 'consolidation') {
    const first = source.rangeSets.find(rs => !rs.area.invalid);
    return first?.area;
  }
  if (source.kind === 'range') {
    return source.area.invalid ? undefined : source.area;
  }
  const table = document.names.find(entry => entry.id === source.tableId && entry.isTable);
  if (!table || table.area.invalid) return undefined;
  const totalOffset = table.design?.totalRow ? 1 : 0;
  return {
    ...table.area,
    rows: Math.max(1, table.area.rows - totalOffset),
  };
}

function cellKeyCoord(coord: { readonly row: number; readonly column: number }): number {
  return (coord.row - 1) * 16_384 + (coord.column - 1);
}

const monthShortLabels = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'] as const;

function excelSerialToUtcDate(serial: number): Date {
  return new Date(Math.round((serial - 25_569) * 86_400_000));
}

function formatDateSerialShort(serial: number): string {
  const dt = excelSerialToUtcDate(serial);
  const dd = String(dt.getUTCDate()).padStart(2, '0');
  const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
  const yyyy = dt.getUTCFullYear();
  return `${dd}-${mm}-${yyyy}`;
}

function computeGroupedValue(raw: PivotScalar, group: PivotFieldGroup): PivotScalar {
  if (raw === null || raw === '') return null;
  if (typeof raw !== 'number' || !Number.isFinite(raw)) return raw;
  if (group.groupBy === 'range') {
    const step = group.step && group.step > 0 ? group.step : 10;
    const start = group.start ?? 0;
    if (group.start !== undefined && raw < group.start) return `<${group.start}`;
    if (group.end !== undefined && raw > group.end) return `>${group.end}`;
    const bucketIdx = Math.floor((raw - start) / step);
    const lo = start + bucketIdx * step;
    const hi = lo + step;
    const fmtBound = (n: number) => Number.isInteger(n) ? String(n) : String(Math.round(n * 100) / 100);
    return `${fmtBound(lo)}-${fmtBound(hi)}`;
  }
  if (group.start !== undefined && raw < group.start) return `<${formatDateSerialShort(group.start)}`;
  if (group.end !== undefined && raw > group.end) return `>${formatDateSerialShort(group.end)}`;
  const dt = excelSerialToUtcDate(raw);
  switch (group.groupBy) {
    case 'years': return String(dt.getUTCFullYear());
    case 'quarters': return `Qtr${Math.floor(dt.getUTCMonth() / 3) + 1}`;
    case 'months': return monthShortLabels[dt.getUTCMonth()]!;
    case 'days': return `${dt.getUTCDate()}-${monthShortLabels[dt.getUTCMonth()]!}`;
    case 'hours': return String(dt.getUTCHours()).padStart(2, '0');
    case 'minutes': return `:${String(dt.getUTCMinutes()).padStart(2, '0')}`;
    case 'seconds': return `:${String(dt.getUTCSeconds()).padStart(2, '0')}`;
  }
}

export function extractPivotRecords(
  document: WorkbookDocument,
  source: PivotSource,
  fieldGroups?: readonly PivotFieldGroup[],
): {
  readonly fields: readonly string[];
  readonly records: readonly PivotRecord[];
  readonly fieldFormats: Readonly<Record<string, string>>;
} {
  let rawFields: string[];
  const fieldFormats: Record<string, string> = {};
  const records: PivotRecord[] = [];

  if (source.kind === 'consolidation') {
    const pageCount = Math.max(
      source.pageFieldNames?.length ?? 0,
      ...source.rangeSets.map(rs => rs.pageItems?.length ?? 0),
    );
    const pageFieldNames = Array.from(
      { length: pageCount },
      (_, i) => source.pageFieldNames?.[i] ?? `Page${i + 1}`,
    );
    rawFields = ['Row', 'Column', 'Value', ...pageFieldNames];
    source.rangeSets.forEach((rs, rsIdx) => {
      if (rs.area.invalid || rs.area.rows < 2 || rs.area.columns < 2) return;
      const sheet = document.sheets.find(s => s.id === rs.area.sheetId);
      if (!sheet) return;
      const byKey = new Map<number, CellDocument>(sheet.cells.map(cell => [cellKeyCoord(cell), cell]));
      const colHeaders: string[] = [];
      for (let c = 1; c < rs.area.columns; c++) {
        const hv = readCellScalar(byKey.get(cellKeyCoord({ row: rs.area.row, column: rs.area.column + c })));
        const lbl = formatPivotItemLabel(hv);
        colHeaders.push(lbl === '(blank)' ? `Column${c}` : lbl.trim());
      }
      const pageEntries: Record<string, PivotScalar> = {};
      for (let p = 0; p < pageCount; p++) {
        pageEntries[pageFieldNames[p]!] = rs.pageItems?.[p] ?? `Item${rsIdx + 1}`;
      }
      for (let r = 1; r < rs.area.rows; r++) {
        const rowIndex = rs.area.row + r;
        const rowCell = byKey.get(cellKeyCoord({ row: rowIndex, column: rs.area.column }));
        const rowVal = readCellScalar(rowCell);
        if (fieldFormats.Row === undefined && rowVal !== null && rowVal !== '' && rowCell?.style?.numberFormat && rowCell.style.numberFormat !== 'General') {
          fieldFormats.Row = rowCell.style.numberFormat;
        }
        for (let c = 1; c < rs.area.columns; c++) {
          const valCell = byKey.get(cellKeyCoord({ row: rowIndex, column: rs.area.column + c }));
          const val = readCellScalar(valCell);
          if (fieldFormats.Value === undefined && val !== null && val !== '' && valCell?.style?.numberFormat && valCell.style.numberFormat !== 'General') {
            fieldFormats.Value = valCell.style.numberFormat;
          }
          if (rowVal === null && val === null) continue;
          records.push({
            Row: rowVal,
            Column: colHeaders[c - 1]!,
            Value: val,
            ...pageEntries,
          });
        }
      }
    });
  } else {
    const extent = resolvePivotSourceExtent(document, source);
    if (!extent) return { fields: [], records: [], fieldFormats: {} };
    const sheet = document.sheets.find(s => s.id === extent.sheetId);
    if (!sheet) return { fields: [], records: [], fieldFormats: {} };

    const byKey = new Map<number, CellDocument>(sheet.cells.map(cell => [cellKeyCoord(cell), cell]));
    const rowFormats = new Map<number, string>();
    for (const dim of sheet.rows) {
      if (dim.style?.numberFormat) rowFormats.set(dim.index, dim.style.numberFormat);
    }
    const colFormats = new Map<number, string>();
    for (const dim of sheet.columns) {
      if (dim.style?.numberFormat) colFormats.set(dim.index, dim.style.numberFormat);
    }

    rawFields = [];
    const used = new Map<string, number>();

    for (let c = 0; c < extent.columns; c++) {
      const raw = readCellScalar(byKey.get(cellKeyCoord({ row: extent.row, column: extent.column + c })));
      const base = raw === null || formatPivotItemLabel(raw) === '(blank)' ? `Column${c + 1}` : formatPivotItemLabel(raw).trim();
      const upper = base.toUpperCase();
      const seen = used.get(upper) ?? 0;
      const unique = seen === 0 ? base : `${base}${seen + 1}`;
      used.set(upper, seen + 1);
      rawFields.push(unique);
    }

    for (let r = 1; r < extent.rows; r++) {
      const rowIndex = extent.row + r;
      const record: Record<string, PivotScalar> = {};
      let hasValue = false;
      for (let c = 0; c < extent.columns; c++) {
        const colIndex = extent.column + c;
        const cell = byKey.get(cellKeyCoord({ row: rowIndex, column: colIndex }));
        const val = readCellScalar(cell);
        if (val !== null && val !== '') hasValue = true;
        const fieldName = rawFields[c]!;
        record[fieldName] = val;
        if (fieldFormats[fieldName] === undefined && val !== null && val !== '') {
          const fmt = cell?.style?.numberFormat ?? rowFormats.get(rowIndex) ?? colFormats.get(colIndex);
          if (fmt && fmt !== 'General') fieldFormats[fieldName] = fmt;
        }
      }
      if (hasValue) records.push(record);
    }
    for (let c = 0; c < extent.columns; c++) {
      const fieldName = rawFields[c]!;
      if (fieldFormats[fieldName] === undefined) {
        const colFmt = colFormats.get(extent.column + c);
        if (colFmt && colFmt !== 'General') fieldFormats[fieldName] = colFmt;
      }
    }
  }
  if (!fieldGroups?.length) {
    return { fields: rawFields, records, fieldFormats };
  }
  const fieldsOut = [...rawFields];
  const existingSet = new Set(fieldsOut.map(f => f.toLowerCase()));
  for (const group of fieldGroups) {
    if (!existingSet.has(group.name.toLowerCase())) {
      fieldsOut.push(group.name);
      existingSet.add(group.name.toLowerCase());
    }
    delete fieldFormats[group.name];
  }
  const groupedRecords = records.map(rec => {
    const nextRec: Record<string, PivotScalar> = { ...rec };
    for (const group of fieldGroups) {
      const original = rec[group.baseField] ?? null;
      nextRec[group.name] = computeGroupedValue(original, group);
    }
    return nextRec;
  });
  return { fields: fieldsOut, records: groupedRecords, fieldFormats };
}

type RawValue = { readonly kind: 'blank' } | { readonly kind: 'error'; readonly value: Extract<CellCache, { kind: 'error' }>['value'] } | { readonly kind: 'number'; readonly value: number };

function neumaierSum(nums: readonly number[]): number {
  let sum = 0;
  let comp = 0;
  for (let i = 0; i < nums.length; i++) {
    const x = nums[i]!;
    const t = sum + x;
    comp += Math.abs(sum) >= Math.abs(x) ? (sum - t) + x : (x - t) + sum;
    sum = t;
  }
  const total = sum + comp;
  return Number.isFinite(total) ? Number(total.toPrecision(15)) : total;
}

function aggregateNumbers(values: readonly PivotScalar[], aggregation: PivotAggregation): RawValue {
  if (values.length === 0) return { kind: 'blank' };
  const nonNull = values.filter(v => v !== null && v !== '');
  if (aggregation === 'count') {
    return nonNull.length === 0 ? { kind: 'blank' } : { kind: 'number', value: nonNull.length };
  }
  for (const val of nonNull) {
    if (val && typeof val === 'object') return { kind: 'error', value: val.value };
  }
  const nums = nonNull.filter((v): v is number => typeof v === 'number' && Number.isFinite(v));
  if (aggregation === 'countNumbers') {
    return { kind: 'number', value: nums.length };
  }
  if (nums.length === 0) {
    if (aggregation === 'average' || aggregation === 'stdDev' || aggregation === 'stdDevp' || aggregation === 'var' || aggregation === 'varp') {
      return { kind: 'error', value: '#DIV/0!' };
    }
    return { kind: 'blank' };
  }
  switch (aggregation) {
    case 'sum':
      return { kind: 'number', value: neumaierSum(nums) };
    case 'average': {
      const avg = neumaierSum(nums) / nums.length;
      return { kind: 'number', value: Number.isFinite(avg) ? Number(avg.toPrecision(15)) : avg };
    }
    case 'max':
      return { kind: 'number', value: Math.max(...nums) };
    case 'min':
      return { kind: 'number', value: Math.min(...nums) };
    case 'product':
      return { kind: 'number', value: nums.reduce((acc, n) => acc * n, 1) };
    case 'varp':
    case 'stdDevp': {
      const mean = neumaierSum(nums) / nums.length;
      const variance = nums.reduce((acc, n) => acc + (n - mean) ** 2, 0) / nums.length;
      return { kind: 'number', value: aggregation === 'stdDevp' ? Math.sqrt(variance) : variance };
    }
    case 'var':
    case 'stdDev': {
      if (nums.length < 2) return { kind: 'error', value: '#DIV/0!' };
      const mean = neumaierSum(nums) / nums.length;
      const variance = nums.reduce((acc, n) => acc + (n - mean) ** 2, 0) / (nums.length - 1);
      return { kind: 'number', value: aggregation === 'stdDev' ? Math.sqrt(variance) : variance };
    }
  }
}

function bucketNumericSum(records: readonly PivotRecord[], fieldName: string): number {
  let sum = 0;
  let comp = 0;
  for (const r of records) {
    const v = r[fieldName];
    if (typeof v === 'number' && Number.isFinite(v)) {
      const t = sum + v;
      comp += Math.abs(sum) >= Math.abs(v) ? (sum - t) + v : (v - t) + sum;
      sum = t;
    }
  }
  const total = sum + comp;
  return Number.isFinite(total) ? Number(total.toPrecision(15)) : total;
}

function evaluateCalculatedFieldFormula(
  formula: string,
  records: readonly PivotRecord[],
  fieldNames: readonly string[],
  calculatedFields: readonly PivotCalculatedField[],
  visited: ReadonlySet<string> = new Set(),
): RawValue {
  const src = formula.trim().replace(/^=/u, '').trim();
  if (!src) return { kind: 'number', value: 0 };

  const sourceMap = new Map(fieldNames.map(n => [n.toLowerCase(), n]));
  const calcMap = new Map(calculatedFields.map(cf => [cf.name.toLowerCase(), cf]));
  const allNames = [...new Set([...fieldNames, ...calculatedFields.map(cf => cf.name)])]
    .sort((a, b) => b.length - a.length);

  let pos = 0;
  const skipWs = () => {
    while (pos < src.length && /\s/u.test(src[pos]!)) pos++;
  };

  const resolveFieldValue = (rawName: string): RawValue => {
    const lower = rawName.toLowerCase();
    const calc = calcMap.get(lower);
    if (calc) {
      if (visited.has(lower)) return { kind: 'error', value: '#NAME?' };
      const nextVisited = new Set(visited);
      nextVisited.add(lower);
      return evaluateCalculatedFieldFormula(calc.formula, records, fieldNames, calculatedFields, nextVisited);
    }
    const actual = sourceMap.get(lower);
    if (actual !== undefined) {
      return { kind: 'number', value: bucketNumericSum(records, actual) };
    }
    return { kind: 'error', value: '#NAME?' };
  };

  const parseComparison = (): RawValue => {
    let left = parseAdditive();
    while (true) {
      skipWs();
      let op: string | undefined;
      for (const cand of ['<>', '<=', '>=', '=', '<', '>']) {
        if (src.startsWith(cand, pos)) { op = cand; pos += cand.length; break; }
      }
      if (!op) break;
      const right = parseAdditive();
      if (left.kind === 'error') return left;
      if (right.kind === 'error') return right;
      const lv = left.kind === 'number' ? left.value : 0;
      const rv = right.kind === 'number' ? right.value : 0;
      const matched =
        op === '=' ? lv === rv :
        op === '<>' ? lv !== rv :
        op === '<' ? lv < rv :
        op === '<=' ? lv <= rv :
        op === '>' ? lv > rv :
        lv >= rv;
      left = { kind: 'number', value: matched ? 1 : 0 };
    }
    return left;
  };

  const parseAdditive = (): RawValue => {
    let left = parseMultiplicative();
    while (true) {
      skipWs();
      const ch = src[pos];
      if (ch !== '+' && ch !== '-') break;
      pos++;
      const right = parseMultiplicative();
      if (left.kind === 'error') return left;
      if (right.kind === 'error') return right;
      const lv = left.kind === 'number' ? left.value : 0;
      const rv = right.kind === 'number' ? right.value : 0;
      left = { kind: 'number', value: ch === '+' ? lv + rv : lv - rv };
    }
    return left;
  };

  const parseMultiplicative = (): RawValue => {
    let left = parsePower();
    while (true) {
      skipWs();
      const ch = src[pos];
      if (ch !== '*' && ch !== '/') break;
      pos++;
      const right = parsePower();
      if (left.kind === 'error') return left;
      if (right.kind === 'error') return right;
      const lv = left.kind === 'number' ? left.value : 0;
      const rv = right.kind === 'number' ? right.value : 0;
      if (ch === '/') {
        if (rv === 0) return { kind: 'error', value: '#DIV/0!' };
        left = { kind: 'number', value: lv / rv };
      } else {
        left = { kind: 'number', value: lv * rv };
      }
    }
    return left;
  };

  const parsePower = (): RawValue => {
    const left = parseUnary();
    skipWs();
    if (src[pos] === '^') {
      pos++;
      const right = parsePower();
      if (left.kind === 'error') return left;
      if (right.kind === 'error') return right;
      const lv = left.kind === 'number' ? left.value : 0;
      const rv = right.kind === 'number' ? right.value : 0;
      const res = lv ** rv;
      return Number.isFinite(res) ? { kind: 'number', value: res } : { kind: 'error', value: '#NUM!' };
    }
    return left;
  };

  const parseUnary = (): RawValue => {
    skipWs();
    const ch = src[pos];
    if (ch === '+') { pos++; return parseUnary(); }
    if (ch === '-') {
      pos++;
      const inner = parseUnary();
      if (inner.kind === 'error') return inner;
      return { kind: 'number', value: inner.kind === 'number' ? -inner.value : 0 };
    }
    return parsePrimary();
  };

  const parsePrimary = (): RawValue => {
    skipWs();
    if (pos >= src.length) return { kind: 'error', value: '#VALUE!' };
    const ch = src[pos]!;
    if (ch === '(') {
      pos++;
      const val = parseComparison();
      skipWs();
      if (src[pos] !== ')') return { kind: 'error', value: '#VALUE!' };
      pos++;
      return val;
    }
    if (ch === '\'') {
      pos++;
      let name = '';
      while (pos < src.length) {
        if (src[pos] === '\'') {
          if (src[pos + 1] === '\'') { name += '\''; pos += 2; continue; }
          pos++;
          break;
        }
        name += src[pos++];
      }
      return resolveFieldValue(name);
    }
    if (/[0-9.]/u.test(ch)) {
      const m = /^[0-9]*\.?[0-9]+(?:[eE][+-]?[0-9]+)?/u.exec(src.slice(pos));
      if (!m) return { kind: 'error', value: '#VALUE!' };
      pos += m[0].length;
      const num = Number(m[0]);
      if (!Number.isFinite(num)) return { kind: 'error', value: '#NUM!' };
      return { kind: 'number', value: num };
    }
    // Check function call: IDENT(...)
    const fnMatch = /^([A-Za-z_][A-Za-z0-9_.]*)\s*\(/u.exec(src.slice(pos));
    if (fnMatch) {
      const fnName = fnMatch[1]!.toUpperCase();
      pos += fnMatch[0].length;
      const args: RawValue[] = [];
      skipWs();
      if (src[pos] !== ')') {
        while (true) {
          args.push(parseComparison());
          skipWs();
          if (src[pos] === ',') { pos++; continue; }
          break;
        }
      }
      if (src[pos] !== ')') return { kind: 'error', value: '#VALUE!' };
      pos++;
      return applyCalcFunc(fnName, args);
    }
    // Try longest-prefix match against known field names (handles unquoted spaces/symbols like Profit% or Total Price)
    const sliceLower = src.slice(pos).toLowerCase();
    for (const candidate of allNames) {
      const cl = candidate.toLowerCase();
      if (sliceLower.startsWith(cl)) {
        const nextChar = src[pos + candidate.length];
        if (nextChar === undefined || /[\s+\-*/^(),=<>]/u.test(nextChar)) {
          pos += candidate.length;
          return resolveFieldValue(candidate);
        }
      }
    }
    // Unknown identifier
    const idMatch = /^[A-Za-z_][A-Za-z0-9_.%]*/u.exec(src.slice(pos));
    if (idMatch) {
      pos += idMatch[0].length;
      return { kind: 'error', value: '#NAME?' };
    }
    return { kind: 'error', value: '#VALUE!' };
  };

  const applyCalcFunc = (name: string, args: readonly RawValue[]): RawValue => {
    if (name === 'IF') {
      const cond = args[0];
      if (!cond) return { kind: 'error', value: '#VALUE!' };
      if (cond.kind === 'error') return cond;
      const truthy = cond.kind === 'number' && cond.value !== 0;
      return truthy ? (args[1] ?? { kind: 'number', value: 0 }) : (args[2] ?? { kind: 'number', value: 0 });
    }
    if (name === 'IFERROR') {
      const first = args[0];
      if (!first) return { kind: 'error', value: '#VALUE!' };
      return first.kind === 'error' ? (args[1] ?? { kind: 'number', value: 0 }) : first;
    }
    const nums: number[] = [];
    for (const a of args) {
      if (a.kind === 'error') return a;
      nums.push(a.kind === 'number' ? a.value : 0);
    }
    switch (name) {
      case 'ABS': return { kind: 'number', value: Math.abs(nums[0] ?? 0) };
      case 'INT': return { kind: 'number', value: Math.floor(nums[0] ?? 0) };
      case 'SQRT': {
        const x = nums[0] ?? 0;
        return x < 0 ? { kind: 'error', value: '#NUM!' } : { kind: 'number', value: Math.sqrt(x) };
      }
      case 'ROUND': {
        const x = nums[0] ?? 0;
        const d = Math.trunc(nums[1] ?? 0);
        const f = 10 ** d;
        return { kind: 'number', value: Math.round(x * f) / f };
      }
      case 'MOD': {
        const a = nums[0] ?? 0;
        const b = nums[1] ?? 0;
        return b === 0 ? { kind: 'error', value: '#DIV/0!' } : { kind: 'number', value: a - b * Math.floor(a / b) };
      }
      case 'SUM': return { kind: 'number', value: nums.reduce((acc, v) => acc + v, 0) };
      case 'AVERAGE': return nums.length === 0 ? { kind: 'error', value: '#DIV/0!' } : { kind: 'number', value: nums.reduce((acc, v) => acc + v, 0) / nums.length };
      case 'MIN': return { kind: 'number', value: nums.length === 0 ? 0 : Math.min(...nums) };
      case 'MAX': return { kind: 'number', value: nums.length === 0 ? 0 : Math.max(...nums) };
      default: return { kind: 'error', value: '#NAME?' };
    }
  };

  const result = parseComparison();
  skipWs();
  if (pos !== src.length) return { kind: 'error', value: '#VALUE!' };
  return result;
}

function summarizeBucket(
  records: readonly PivotRecord[],
  field: PivotValueField,
  fieldNames?: readonly string[],
  calculatedFields?: readonly PivotCalculatedField[],
): RawValue {
  if (records.length === 0) return { kind: 'blank' };
  if (calculatedFields?.length && fieldNames) {
    const lower = field.fieldName.toLowerCase();
    const calc = calculatedFields.find(cf => cf.name.toLowerCase() === lower);
    if (calc) {
      return evaluateCalculatedFieldFormula(calc.formula, records, fieldNames, calculatedFields, new Set([lower]));
    }
  }
  return aggregateNumbers(records.map(r => r[field.fieldName] ?? null), field.aggregation);
}

function matchesLabelFilter(item: ItemEntry, filter: PivotLabelFilter, useCustomLists: boolean, customSortLists?: readonly (readonly string[])[]): boolean {
  const label = item.label.toLowerCase();
  const v1 = filter.value.toLowerCase();
  switch (filter.op) {
    case 'equals': return label === v1;
    case 'notEquals': return label !== v1;
    case 'beginsWith': return label.startsWith(v1);
    case 'notBeginsWith': return !label.startsWith(v1);
    case 'endsWith': return label.endsWith(v1);
    case 'notEndsWith': return !label.endsWith(v1);
    case 'contains': return label.includes(v1);
    case 'notContains': return !label.includes(v1);
    case 'greaterThan': return compareScalars(item.raw, filter.value, useCustomLists, customSortLists) > 0;
    case 'greaterThanOrEqual': return compareScalars(item.raw, filter.value, useCustomLists, customSortLists) >= 0;
    case 'lessThan': return compareScalars(item.raw, filter.value, useCustomLists, customSortLists) < 0;
    case 'lessThanOrEqual': return compareScalars(item.raw, filter.value, useCustomLists, customSortLists) <= 0;
    case 'between': {
      const hi = filter.value2 ?? filter.value;
      return compareScalars(item.raw, filter.value, useCustomLists, customSortLists) >= 0 &&
        compareScalars(item.raw, hi, useCustomLists, customSortLists) <= 0;
    }
    case 'notBetween': {
      const hi = filter.value2 ?? filter.value;
      return compareScalars(item.raw, filter.value, useCustomLists, customSortLists) < 0 ||
        compareScalars(item.raw, hi, useCustomLists, customSortLists) > 0;
    }
  }
}

function applyValueFilter<T extends { readonly item: ItemEntry; readonly records: PivotRecord[] }>(
  entries: T[],
  filter: PivotValueFilter,
  values: readonly PivotValueField[],
  sourceFieldNames?: readonly string[],
  calculatedFields?: readonly PivotCalculatedField[],
): T[] {
  const vf = values.find(v => v.id === filter.valueFieldId) ?? values[0];
  if (!vf) return entries;
  if (filter.kind === 'comparison') {
    return entries.filter(entry => {
      const rv = summarizeBucket(entry.records, vf, sourceFieldNames, calculatedFields);
      if (rv.kind !== 'number') return false;
      const num = rv.value;
      switch (filter.op) {
        case 'equals': return num === filter.value;
        case 'notEquals': return num !== filter.value;
        case 'greaterThan': return num > filter.value;
        case 'greaterThanOrEqual': return num >= filter.value;
        case 'lessThan': return num < filter.value;
        case 'lessThanOrEqual': return num <= filter.value;
        case 'between': {
          const lo = Math.min(filter.value, filter.value2 ?? filter.value);
          const hi = Math.max(filter.value, filter.value2 ?? filter.value);
          return num >= lo && num <= hi;
        }
        case 'notBetween': {
          const lo = Math.min(filter.value, filter.value2 ?? filter.value);
          const hi = Math.max(filter.value, filter.value2 ?? filter.value);
          return num < lo || num > hi;
        }
      }
    });
  }
  const scored: { entry: T; value: number }[] = [];
  for (const entry of entries) {
    const rv = summarizeBucket(entry.records, vf, sourceFieldNames, calculatedFields);
    if (rv.kind === 'number') scored.push({ entry, value: rv.value });
  }
  scored.sort((a, b) => filter.direction === 'top' ? (b.value - a.value) : (a.value - b.value));
  const keep = new Set<T>();
  if (filter.mode === 'items') {
    const count = Math.max(0, Math.floor(filter.count));
    if (count > 0 && scored.length > 0) {
      const threshold = scored[Math.min(count, scored.length) - 1]!.value;
      for (const s of scored) {
        if (keep.size < count || s.value === threshold) keep.add(s.entry);
      }
    }
  } else if (filter.mode === 'percent') {
    const totalAbs = scored.reduce((acc, s) => acc + Math.abs(s.value), 0);
    const target = (Math.max(0, filter.count) / 100) * totalAbs;
    let running = 0;
    for (const s of scored) {
      if (keep.size > 0 && running >= target) break;
      keep.add(s.entry);
      running += Math.abs(s.value);
    }
  } else {
    const target = Math.max(0, filter.count);
    let running = 0;
    for (const s of scored) {
      if (keep.size > 0 && running >= target) break;
      keep.add(s.entry);
      running += Math.abs(s.value);
    }
  }
  return entries.filter(e => keep.has(e));
}

function buildAxisTree(
  records: readonly PivotRecord[],
  fields: readonly PivotAxisField[],
  values: readonly PivotValueField[],
  fieldFormats: Readonly<Record<string, string>>,
  level = 0,
  parentKey = '',
  useCustomLists = true,
  customSortLists?: readonly (readonly string[])[],
  sourceFieldNames?: readonly string[],
  calculatedFields?: readonly PivotCalculatedField[],
): readonly AxisNode[] {
  if (level >= fields.length) return [];
  const field = fields[level]!;
  const explicitAxisFmt = field.numberFormat;
  const axisFmt = explicitAxisFmt !== undefined
    ? (/^general$/iu.test(explicitAxisFmt) ? undefined : explicitAxisFmt)
    : fieldFormats[field.fieldName];
  const hidden = new Set((field.hiddenItems ?? []).map(h => h.toLowerCase()));
  const canonicalLabelMap = field.itemOrder?.length
    ? new Map(field.itemOrder.map(l => [l.toLowerCase(), l]))
    : undefined;
  const groups = new Map<string, { item: ItemEntry; records: PivotRecord[] }>();
  for (const record of records) {
    const raw = record[field.fieldName] ?? null;
    const rawLabel = formatPivotItemLabel(raw);
    if (hidden.has(rawLabel.toLowerCase())) continue;
    const label = typeof raw === 'string'
      ? (canonicalLabelMap?.get(rawLabel.toLowerCase()) ?? rawLabel)
      : rawLabel;
    const groupKey = typeof raw === 'string' ? rawLabel.toLowerCase() : label;
    let bucket = groups.get(groupKey);
    if (!bucket) {
      const displayLabel = typeof raw === 'number' && axisFmt && !/^general$/iu.test(axisFmt)
        ? formatNumber(raw, axisFmt).text
        : label;
      bucket = { item: { label, displayLabel, raw }, records: [] };
      groups.set(groupKey, bucket);
    }
    bucket.records.push(record);
  }

  const sortField = field.sort?.byValueFieldId
    ? values.find(v => v.id === field.sort?.byValueFieldId)
    : undefined;
  const sortScope = field.sort?.byScope?.length ? field.sort.byScope : undefined;
  const scopeRecords = (recs: readonly PivotRecord[]): readonly PivotRecord[] => {
    if (!sortScope) return recs;
    return recs.filter(rec =>
      sortScope.every(s => formatPivotItemLabel(rec[s.fieldName] ?? null).toLowerCase() === s.itemLabel.toLowerCase()),
    );
  };
  const orderMap = !field.sort && field.itemOrder?.length
    ? new Map(field.itemOrder.map((label, idx) => [label.toLowerCase(), idx]))
    : undefined;
  let entries = [...groups.values()];
  if (field.labelFilter) {
    const lf = field.labelFilter;
    entries = entries.filter(e => matchesLabelFilter(e.item, lf, useCustomLists, customSortLists));
  }
  if (field.valueFilter) {
    entries = applyValueFilter(entries, field.valueFilter, values, sourceFieldNames, calculatedFields);
  }
  entries.sort((left, right) => {
    if (field.sort) {
      if (sortField) {
        const lv = summarizeBucket(scopeRecords(left.records), sortField, sourceFieldNames, calculatedFields);
        const rv = summarizeBucket(scopeRecords(right.records), sortField, sourceFieldNames, calculatedFields);
        if (lv.kind !== 'number' && rv.kind !== 'number') {
          const tie = compareScalars(left.item.raw, right.item.raw, useCustomLists, customSortLists);
          return field.sort.direction === 'desc' ? -tie : tie;
        }
        if (lv.kind !== 'number') return 1;
        if (rv.kind !== 'number') return -1;
        const cmp = lv.value - rv.value;
        if (cmp !== 0) return field.sort.direction === 'desc' ? -cmp : cmp;
        const tie = compareScalars(left.item.raw, right.item.raw, useCustomLists, customSortLists);
        return field.sort.direction === 'desc' ? -tie : tie;
      }
      const cmp = compareScalars(left.item.raw, right.item.raw, useCustomLists, customSortLists);
      return field.sort.direction === 'desc' ? -cmp : cmp;
    }
    if (orderMap) {
      const li = orderMap.get(left.item.label.toLowerCase()) ?? Number.POSITIVE_INFINITY;
      const ri = orderMap.get(right.item.label.toLowerCase()) ?? Number.POSITIVE_INFINITY;
      if (li !== ri) return li - ri;
    }
    return compareScalars(left.item.raw, right.item.raw, useCustomLists, customSortLists);
  });

  return entries.map(({ item, records: groupRecords }) => {
    const key = parentKey ? `${parentKey}\u0000${item.label}` : item.label;
    return {
      level,
      fieldName: field.fieldName,
      item,
      key,
      parentKey,
      records: groupRecords,
      children: buildAxisTree(groupRecords, fields, values, fieldFormats, level + 1, key, useCustomLists, customSortLists, sourceFieldNames, calculatedFields),
      subtotal: field.subtotal ?? 'automatic',
    };
  });
}

function flattenAxis(
  nodes: readonly AxisNode[],
  fields: readonly PivotAxisField[],
  subtotals: PivotTableDocument['subtotals'],
  collapsedKeys: ReadonlySet<string>,
  repeatLabels: boolean,
  reportLayout: PivotTableDocument['reportLayout'] = 'compact',
  path: readonly AxisNode[] = [],
): readonly AxisLine[] {
  const lines: AxisLine[] = [];
  for (const node of nodes) {
    const currentPath = [...path, node];
    const hasChildren = node.children.length > 0 && node.level < fields.length - 1;
    const collapsed = collapsedKeys.has(node.key.toLowerCase());
    const showSubtotals = hasChildren && !collapsed && subtotals !== 'off' && node.subtotal !== 'none';
    const childLines = hasChildren && !collapsed
      ? flattenAxis(node.children, fields, subtotals, collapsedKeys, repeatLabels, reportLayout, currentPath)
      : [];

    if (!hasChildren || collapsed) {
      lines.push({
        kind: 'item',
        node,
        path: currentPath,
        valueIndex: 0,
        label: node.item.displayLabel,
        level: node.level,
        hasChildren,
        collapsed,
        ...(hasChildren && { collapsibleKey: node.key }),
        records: node.records,
      });
      continue;
    }

    if (reportLayout === 'tabular') {
      lines.push(...childLines);
      if (showSubtotals) {
        lines.push({
          kind: 'subtotal',
          node,
          path: currentPath,
          valueIndex: 0,
          label: `${node.item.displayLabel} Total`,
          level: node.level,
          hasChildren: false,
          collapsed: false,
          records: node.records,
        });
      }
      continue;
    }

    if (showSubtotals && subtotals === 'top') {
      lines.push({
        kind: 'subtotal',
        node,
        path: currentPath,
        valueIndex: 0,
        label: node.item.displayLabel,
        level: node.level,
        hasChildren: true,
        collapsed: false,
        collapsibleKey: node.key,
        records: node.records,
      });
    } else {
      // Compact/outline still renders a parent header row when subtotals are off or at bottom.
      lines.push({
        kind: 'item',
        node,
        path: currentPath,
        valueIndex: 0,
        label: node.item.displayLabel,
        level: node.level,
        hasChildren: true,
        collapsed: false,
        collapsibleKey: node.key,
        records: [],
      });
    }
    lines.push(...childLines);
    if (showSubtotals && subtotals === 'bottom') {
      lines.push({
        kind: 'subtotal',
        node,
        path: currentPath,
        valueIndex: 0,
        label: `${node.item.displayLabel} Total`,
        level: node.level,
        hasChildren: false,
        collapsed: false,
        records: node.records,
      });
    }
  }
  return lines;
}

function expandAxisWithValues(
  lines: readonly AxisLine[],
  valueCount: number,
  outer = false,
): readonly AxisLine[] {
  if (valueCount <= 1) return lines;
  const expanded: AxisLine[] = [];
  if (outer) {
    for (let v = 0; v < valueCount; v++) {
      for (const line of lines) {
        expanded.push({ ...line, valueIndex: v });
      }
    }
    return expanded;
  }
  for (const line of lines) {
    for (let v = 0; v < valueCount; v++) {
      expanded.push({ ...line, valueIndex: v });
    }
  }
  return expanded;
}

function intersectRecords(rowRecords: readonly PivotRecord[], colRecords: readonly PivotRecord[]): readonly PivotRecord[] {
  if (rowRecords.length === 0 || colRecords.length === 0) return [];
  const colSet = new Set(colRecords);
  return rowRecords.filter(r => colSet.has(r));
}

function resolveShowValuesAs(
  mode: PivotShowValuesAs,
  rawMatrix: readonly (readonly RawValue[])[],
  rowLines: readonly AxisLine[],
  colLines: readonly AxisLine[],
  rIdx: number,
  cIdx: number,
  rowTotalColIndex: number | undefined,
  colTotalRowIndex: number | undefined,
  valueField: PivotValueField,
): RawValue {
  const val = rawMatrix[rIdx]![cIdx]!;
  const parentKeyOf = (line: AxisLine) =>
    line.path.length > 1 ? line.path[line.path.length - 2]!.key.toLowerCase() : '';
  if (mode === 'percentOf') {
    const targetField = valueField.baseField?.toLowerCase();
    const baseItem = valueField.baseItem;
    const baseItemLower = baseItem?.toLowerCase();
    const baseOnRow = targetField
      ? rowLines.some(l => l.node?.fieldName.toLowerCase() === targetField)
      : false;
    const baseOnCol = targetField
      ? colLines.some(l => l.node?.fieldName.toLowerCase() === targetField)
      : false;
    if (rowLines[rIdx]!.kind === 'grandTotal' && baseOnRow) return { kind: 'blank' };
    if (colLines[cIdx]!.kind === 'grandTotal' && baseOnCol) return { kind: 'blank' };
    const rowParent = parentKeyOf(rowLines[rIdx]!);
    const colParent = parentKeyOf(colLines[cIdx]!);
    let baseVal: RawValue | undefined;
    let isBaseSelf = false;
    if (baseItem === '(previous)') {
      if (baseOnCol) {
        for (let p = cIdx - 1; p >= 0; p--) {
          if (colLines[p]!.kind === 'item' && colLines[p]!.valueIndex === colLines[cIdx]!.valueIndex &&
            parentKeyOf(colLines[p]!) === colParent) {
            baseVal = rawMatrix[rIdx]![p];
            break;
          }
        }
      } else {
        for (let p = rIdx - 1; p >= 0; p--) {
          if (rowLines[p]!.kind === 'item' && rowLines[p]!.valueIndex === rowLines[rIdx]!.valueIndex &&
            parentKeyOf(rowLines[p]!) === rowParent) {
            baseVal = rawMatrix[p]![cIdx];
            break;
          }
        }
      }
    } else if (baseItem === '(next)') {
      if (baseOnCol) {
        for (let p = cIdx + 1; p < colLines.length; p++) {
          if (colLines[p]!.kind === 'item' && colLines[p]!.valueIndex === colLines[cIdx]!.valueIndex &&
            parentKeyOf(colLines[p]!) === colParent) {
            baseVal = rawMatrix[rIdx]![p];
            break;
          }
        }
      } else {
        for (let p = rIdx + 1; p < rowLines.length; p++) {
          if (rowLines[p]!.kind === 'item' && rowLines[p]!.valueIndex === rowLines[rIdx]!.valueIndex &&
            parentKeyOf(rowLines[p]!) === rowParent) {
            baseVal = rawMatrix[p]![cIdx];
            break;
          }
        }
      }
    } else if (baseItemLower !== undefined) {
      const rowMatch = rowLines.findIndex(l =>
        l.kind === 'item' && l.valueIndex === rowLines[rIdx]!.valueIndex &&
        parentKeyOf(l) === rowParent &&
        (targetField ? l.node?.fieldName.toLowerCase() === targetField : true) &&
        l.node?.item.label.toLowerCase() === baseItemLower);
      if (rowMatch >= 0) {
        baseVal = rawMatrix[rowMatch]![cIdx];
        isBaseSelf = rowMatch === rIdx;
      } else {
        const colMatch = colLines.findIndex(l =>
          l.kind === 'item' && l.valueIndex === colLines[cIdx]!.valueIndex &&
          parentKeyOf(l) === colParent &&
          (targetField ? l.node?.fieldName.toLowerCase() === targetField : true) &&
          l.node?.item.label.toLowerCase() === baseItemLower);
        if (colMatch >= 0) {
          baseVal = rawMatrix[rIdx]![colMatch];
          isBaseSelf = colMatch === cIdx;
        }
      }
    }
    if (val.kind === 'error') return val;
    if (val.kind === 'blank') {
      if (!isBaseSelf && (!baseVal || baseVal.kind === 'blank')) return { kind: 'error', value: '#NULL!' };
      return { kind: 'blank' };
    }
    if (!baseVal || baseVal.kind === 'blank') return { kind: 'blank' };
    if (baseVal.kind === 'error') return baseVal;
    if (baseVal.value === 0) return { kind: 'error', value: '#DIV/0!' };
    return { kind: 'number', value: val.value / baseVal.value };
  }
  if (val.kind !== 'number' || mode === 'none') return val;
  const gRow = colTotalRowIndex ?? rowLines.length - 1;
  const gCol = rowTotalColIndex ?? colLines.length - 1;
  const grand = rawMatrix[gRow]?.[gCol];
  const div = (num: number, den: RawValue | undefined): RawValue => {
    if (!den || den.kind === 'error') return den ?? { kind: 'error', value: '#DIV/0!' };
    if (den.kind === 'blank' || den.value === 0) return { kind: 'error', value: '#DIV/0!' };
    return { kind: 'number', value: num / den.value };
  };

  switch (mode) {
    case 'percentOfGrandTotal':
      return div(val.value, grand);
    case 'percentOfColumnTotal':
      return div(val.value, rawMatrix[gRow]?.[cIdx]);
    case 'percentOfRowTotal':
      return div(val.value, rawMatrix[rIdx]?.[gCol]);
    case 'percentOfParentRowTotal': {
      const path = rowLines[rIdx]!.path;
      if (path.length <= 1) return div(val.value, rawMatrix[gRow]?.[cIdx]);
      const parentKey = path[path.length - 2]!.key;
      const parentIdx = rowLines.findIndex(l => l.node?.key === parentKey && l.kind === 'subtotal');
      return parentIdx >= 0 ? div(val.value, rawMatrix[parentIdx]?.[cIdx]) : div(val.value, rawMatrix[gRow]?.[cIdx]);
    }
    case 'percentOfParentColumnTotal': {
      const path = colLines[cIdx]!.path;
      if (path.length <= 1) return div(val.value, rawMatrix[rIdx]?.[gCol]);
      const parentKey = path[path.length - 2]!.key;
      const parentIdx = colLines.findIndex(l => l.node?.key === parentKey && l.kind === 'subtotal');
      return parentIdx >= 0 ? div(val.value, rawMatrix[rIdx]?.[parentIdx]) : div(val.value, rawMatrix[rIdx]?.[gCol]);
    }
    case 'differenceFrom':
    case 'percentDifferenceFrom': {
      const baseItem = valueField.baseItem;
      let baseVal: RawValue | undefined;
      if (baseItem === '(previous)') {
        for (let p = rIdx - 1; p >= 0; p--) {
          if (rowLines[p]!.kind === 'item' && rowLines[p]!.valueIndex === rowLines[rIdx]!.valueIndex) {
            baseVal = rawMatrix[p]![cIdx];
            break;
          }
        }
      } else if (baseItem === '(next)') {
        for (let p = rIdx + 1; p < rowLines.length; p++) {
          if (rowLines[p]!.kind === 'item' && rowLines[p]!.valueIndex === rowLines[rIdx]!.valueIndex) {
            baseVal = rawMatrix[p]![cIdx];
            break;
          }
        }
      } else if (baseItem !== undefined) {
        const targetField = valueField.baseField?.toLowerCase();
        const baseItemLower = baseItem.toLowerCase();
        const rowParent = parentKeyOf(rowLines[rIdx]!);
        const colParent = parentKeyOf(colLines[cIdx]!);
        const rowMatch = rowLines.findIndex((l, idx) =>
          l.kind === 'item' && l.valueIndex === rowLines[rIdx]!.valueIndex &&
          parentKeyOf(l) === rowParent &&
          (targetField ? l.node?.fieldName.toLowerCase() === targetField : true) &&
          l.node?.item.label.toLowerCase() === baseItemLower && idx >= 0);
        if (rowMatch >= 0) baseVal = rawMatrix[rowMatch]![cIdx];
        else {
          const colMatch = colLines.findIndex(l =>
            l.kind === 'item' && l.valueIndex === colLines[cIdx]!.valueIndex &&
            parentKeyOf(l) === colParent &&
            (targetField ? l.node?.fieldName.toLowerCase() === targetField : true) &&
            l.node?.item.label.toLowerCase() === baseItemLower);
          if (colMatch >= 0) baseVal = rawMatrix[rIdx]![colMatch];
        }
      }
      if (!baseVal || baseVal.kind === 'blank') return { kind: 'blank' };
      if (baseVal.kind === 'error') return baseVal;
      if (mode === 'differenceFrom') return { kind: 'number', value: val.value - baseVal.value };
      if (baseVal.value === 0) return { kind: 'error', value: '#DIV/0!' };
      return { kind: 'number', value: (val.value - baseVal.value) / Math.abs(baseVal.value) };
    }
    case 'runningTotalIn': {
      const targetRow = rowLines[rIdx]!;
      const parentKey = targetRow.path.length > 1 ? targetRow.path[targetRow.path.length - 2]!.key : '';
      let sum = 0;
      for (let i = 0; i <= rIdx; i++) {
        const cur = rowLines[i]!;
        if (cur.kind !== 'item' || cur.valueIndex !== targetRow.valueIndex) continue;
        const curParent = cur.path.length > 1 ? cur.path[cur.path.length - 2]!.key : '';
        if (curParent !== parentKey) continue;
        const cell = rawMatrix[i]![cIdx]!;
        if (cell.kind === 'number') sum += cell.value;
      }
      return { kind: 'number', value: sum };
    }
    case 'rankAscending':
    case 'rankDescending': {
      const targetRow = rowLines[rIdx]!;
      if (targetRow.kind !== 'item') return { kind: 'blank' };
      const peers: number[] = [];
      for (let i = 0; i < rowLines.length; i++) {
        const cur = rowLines[i]!;
        if (cur.kind !== 'item' || cur.valueIndex !== targetRow.valueIndex) continue;
        const cell = rawMatrix[i]![cIdx]!;
        if (cell.kind === 'number') peers.push(cell.value);
      }
      const rank = 1 + peers.filter(p => (mode === 'rankAscending' ? p < val.value : p > val.value)).length;
      return { kind: 'number', value: rank };
    }
    case 'index': {
      const rowTotal = rawMatrix[rIdx]?.[gCol];
      const colTotal = rawMatrix[gRow]?.[cIdx];
      if (!rowTotal || !colTotal || !grand || rowTotal.kind !== 'number' || colTotal.kind !== 'number' || grand.kind !== 'number') {
        return { kind: 'error', value: '#DIV/0!' };
      }
      const den = rowTotal.value * colTotal.value;
      if (den === 0) return { kind: 'error', value: '#DIV/0!' };
      return { kind: 'number', value: (val.value * grand.value) / den };
    }
  }
}

function contentAndCache(raw: RawValue): { content: CellContent; cache?: CellCache } {
  if (raw.kind === 'blank') return { content: { kind: 'blank' } };
  if (raw.kind === 'error') return { content: { kind: 'blank' }, cache: { kind: 'error', value: raw.value } };
  return { content: { kind: 'number', value: raw.value } };
}

interface InternalPivotResult {
  readonly evaluation: PivotEvaluationResult;
  readonly fieldFormats: Readonly<Record<string, string>>;
  readonly rowHeaderRowOffset: number;
  readonly headerBannerRow: number;
  readonly labelColCount: number;
  readonly dataStartCol: number;
  readonly dataBuckets: ReadonlyMap<string, readonly PivotRecord[]>;
  readonly dataRowLineIndex: ReadonlyMap<number, number>;
  readonly rowLines: readonly AxisLine[];
  readonly colLines: readonly AxisLine[];
  readonly displayMatrix: readonly (readonly RawValue[])[];
  readonly valuesInRows: boolean;
  readonly hasMultipleValues: boolean;
}

export type PivotEvaluationCache = Map<string, InternalPivotResult>;

function evaluatePivotInternal(
  document: WorkbookDocument,
  pivot: PivotTableDocument,
  evalOptions?: PivotEvaluationOptions,
): InternalPivotResult {
  const { fields, records: allRecords, fieldFormats } = extractPivotRecords(document, pivot.source, pivot.fieldGroups);
  const date1904 = document.dateSystem === '1904';
  const connectedSlicers = (document.slicers ?? []).filter(
    s => s.pivotIds.includes(pivot.id) && s.selectedItems && s.selectedItems.length > 0,
  );
  const connectedTimelines = (document.timelines ?? []).filter(
    t => t.pivotIds.includes(pivot.id) && (t.startDate || t.endDate),
  );
  const rawTimelineSource = connectedTimelines.length > 0 && pivot.fieldGroups?.length
    ? extractPivotRecords(document, pivot.source)
    : undefined;
  const filteredRecords = allRecords.filter((record, recIdx) =>
    pivot.filters.every(filter => {
      if (!filter.hiddenItems?.length) return true;
      const raw = record[filter.fieldName] ?? null;
      const fmt = fieldFormats[filter.fieldName];
      const rawLower = formatPivotItemLabel(raw).toLowerCase();
      const fmtLower = fmt ? formatPivotItemLabel(raw, fmt, date1904).toLowerCase() : rawLower;
      return !filter.hiddenItems.some(h => {
        const lower = h.toLowerCase();
        return lower === rawLower || lower === fmtLower;
      });
    }) &&
    connectedSlicers.every(slicer => {
      const fmt = fieldFormats[slicer.fieldName];
      const raw = record[slicer.fieldName] ?? null;
      const target = formatPivotItemLabel(raw, fmt).toLowerCase();
      const rawStr = formatPivotItemLabel(raw).toLowerCase();
      const isoDate = parsePivotDateValue(raw, fmt);
      return slicer.selectedItems!.some(item => {
        const lower = item.toLowerCase();
        if (lower === target || lower === rawStr) return true;
        if (isoDate) {
          const itemIso = parsePivotDateValue(item);
          if (itemIso && itemIso === isoDate) return true;
        }
        return false;
      });
    }) &&
    connectedTimelines.every(timeline => {
      const rawRec = rawTimelineSource?.records[recIdx] ?? record;
      const rawFmt = rawTimelineSource?.fieldFormats[timeline.fieldName] ?? fieldFormats[timeline.fieldName];
      const parsed = parsePivotDateValue(rawRec[timeline.fieldName] ?? null, rawFmt);
      if (!parsed) return false;
      return dateMatchesTimelineRange(parsed, timeline.startDate, timeline.endDate);
    }),
  );

  const collapsed = new Set((pivot.collapsedKeys ?? []).map(k => k.toLowerCase()));
  const valuesInRows = Boolean(pivot.valuesInRows);
  const hasMultipleValues = pivot.values.length > 1;
  const repeatLabels = Boolean(pivot.repeatLabels);
  const palette = resolvePivotStylePalette(pivot.style, document.theme, document.customTableStyles, document.customPivotStyles);
  const styleOptions = pivot.styleOptions;
  const showButtons = pivot.showButtons !== false;
  const showFieldHeaders = pivot.showFieldHeaders !== false;

  const headerStyle: CellStyle = {
    bold: true,
    ...(styleOptions.columnHeaders
      ? {
        ...(palette.headerFill && { fillRgb: palette.headerFill }),
        ...(palette.headerText && { textRgb: palette.headerText }),
      }
      : {
        ...(palette.plainFill && { fillRgb: palette.plainFill }),
        ...(palette.bodyText && { textRgb: palette.bodyText }),
      }),
    ...(palette.accentBorder && { borderDetails: { bottom: { style: 'thin', rgb: palette.accentBorder } } }),
  };
  const totalStyleBase: CellStyle = {
    bold: true,
    ...(palette.totalFill && { fillRgb: palette.totalFill }),
    ...(palette.totalText && { textRgb: palette.totalText }),
    ...(palette.accentBorder && { borderDetails: { top: { style: 'thin', rgb: palette.accentBorder } } }),
  };
  const bodyBorderColor = palette.dividerColor ?? palette.accentBorder;
  const bodyBorders: CellStyle['borderDetails'] | undefined = bodyBorderColor
    ? (palette.hasInnerGrid
      ? {
        top: { style: 'thin', rgb: bodyBorderColor },
        right: { style: 'thin', rgb: bodyBorderColor },
        bottom: { style: 'thin', rgb: bodyBorderColor },
        left: { style: 'thin', rgb: bodyBorderColor },
      }
      : palette.hasHorizontalLines
        ? { bottom: { style: 'thin', rgb: bodyBorderColor } }
        : undefined)
    : undefined;
  const resolveBodyVisual = (
    role: 'grandTotal' | 'subtotal' | 'rowHeader' | 'band' | 'plain',
  ): CellStyle | undefined => {
    if (role === 'grandTotal') {
      return totalStyleBase;
    }
    const fillRgb = role === 'subtotal'
      ? palette.subtotalFill
      : role === 'rowHeader'
        ? palette.rowHeaderFill
        : role === 'band'
          ? palette.bandFill
          : palette.plainFill;
    const textRgb = role === 'subtotal'
      ? palette.subtotalText
      : role === 'rowHeader'
        ? palette.rowHeaderText
        : palette.bodyText;
    if (!fillRgb && !textRgb && !bodyBorders) return undefined;
    return {
      ...(fillRgb && { fillRgb }),
      ...(textRgb && { textRgb }),
      ...(bodyBorders && { borderDetails: bodyBorders }),
    };
  };

  const cells: PivotCellOutput[] = [];
  const merges: PivotMergeRange[] = [];
  const dataBuckets = new Map<string, readonly PivotRecord[]>();
  const useCustomLists = pivot.useCustomLists !== false;
  const compactIndent = Math.max(0, Math.min(127, Math.floor(pivot.compactIndent ?? 1)));
  const mergeLabels = pivot.mergeLabels === true;
  const showErrorCells = pivot.showErrorCells === true;
  const showEmptyCells = pivot.showEmptyCells !== false;
  const hideValuesRow = pivot.hideValuesRow === true;
  const showEmptyLabels = pivot.showEmptyLabels !== false;
  let rowCursor = 0;

  if (pivot.filters.length > 0) {
    const wrapRaw = Math.max(0, Math.floor(pivot.filterFieldsPerColumn ?? 0));
    const overThenDown = pivot.filterLayout === 'overThenDown';
    const wrap = wrapRaw > 0 ? wrapRaw : pivot.filters.length;
    let maxFilterRow = 0;
    for (let i = 0; i < pivot.filters.length; i++) {
      const filter = pivot.filters[i]!;
      const hidden = new Set((filter.hiddenItems ?? []).map(h => h.toLowerCase()));
      const fmt = fieldFormats[filter.fieldName];
      const distinctByKey = new Map<string, { readonly key: string; readonly raw: PivotScalar; readonly label: string }>();
      for (const r of allRecords) {
        const raw = r[filter.fieldName] ?? null;
        const key = formatPivotItemLabel(raw);
        if (!distinctByKey.has(key)) {
          distinctByKey.set(key, { key, raw, label: formatPivotItemLabel(raw, fmt, date1904) });
        }
      }
      const distinct = [...distinctByKey.values()];
      const visible = distinct.filter(item => !hidden.has(item.key.toLowerCase()) && !hidden.has(item.label.toLowerCase()));
      let filterContent: CellContent;
      let filterNumberFormat: string | undefined;
      if (visible.length === distinct.length) {
        filterContent = { kind: 'text', value: '(All)' };
      } else if (visible.length === 1) {
        const single = visible[0]!;
        if (typeof single.raw === 'number') {
          filterContent = { kind: 'number', value: single.raw };
          filterNumberFormat = fmt;
        } else if (typeof single.raw === 'boolean') {
          filterContent = { kind: 'boolean', value: single.raw };
        } else {
          filterContent = { kind: 'text', value: single.label };
        }
      } else {
        filterContent = { kind: 'text', value: '(Multiple Items)' };
      }
      const fRow = overThenDown ? Math.floor(i / wrap) : (i % wrap);
      const fCol = (overThenDown ? (i % wrap) : Math.floor(i / wrap)) * 3;
      if (fRow > maxFilterRow) maxFilterRow = fRow;
      cells.push({
        rowOffset: fRow, colOffset: fCol,
        content: { kind: 'text', value: filter.fieldName },
        style: {
          bold: true,
          ...(palette.filterFill && { fillRgb: palette.filterFill }),
          ...(palette.filterText && { textRgb: palette.filterText }),
        },
        role: 'filter', fieldName: filter.fieldName,
        formatKey: `filter:${filter.fieldName}:lbl`,
      });
      cells.push({
        rowOffset: fRow, colOffset: fCol + 1,
        content: filterContent,
        style: {
          alignment: 'left',
          ...(palette.filterFill && { fillRgb: palette.filterFill }),
          ...(palette.filterText && { textRgb: palette.filterText }),
          ...(filterNumberFormat && { numberFormat: filterNumberFormat }),
        },
        role: 'filter', fieldName: filter.fieldName,
        formatKey: `filter:${filter.fieldName}:val`,
      });
    }
    rowCursor = maxFilterRow + 2; // Blank row between Report Filters and PivotTable body.
  }

  if (pivot.rows.length === 0 && pivot.columns.length === 0 && pivot.values.length === 0) {
    cells.push({
      rowOffset: rowCursor, colOffset: 0,
      content: { kind: 'text', value: pivot.name },
      style: headerStyle, role: 'header',
    });
    return {
      evaluation: { rows: rowCursor + 1, columns: 1, cells, fields, recordCount: filteredRecords.length },
      fieldFormats,
      rowHeaderRowOffset: rowCursor,
      headerBannerRow: rowCursor,
      labelColCount: 1,
      dataStartCol: 1,
      dataBuckets,
      dataRowLineIndex: new Map(),
      rowLines: [],
      colLines: [],
      displayMatrix: [],
      valuesInRows,
      hasMultipleValues,
    };
  }

  const visibleRecords = filteredRecords.filter(record =>
    pivot.rows.every(rf => !rf.hiddenItems?.includes(formatPivotItemLabel(record[rf.fieldName] ?? null))) &&
    pivot.columns.every(cf => !cf.hiddenItems?.includes(formatPivotItemLabel(record[cf.fieldName] ?? null))),
  );

  const rowTree = (pivot.values.length === 0 && !showEmptyLabels)
    ? []
    : buildAxisTree(visibleRecords, pivot.rows, pivot.values, fieldFormats, 0, '', useCustomLists, evalOptions?.customSortLists, fields, pivot.calculatedFields);
  const colTree = (pivot.values.length === 0 && !showEmptyLabels)
    ? []
    : buildAxisTree(visibleRecords, pivot.columns, pivot.values, fieldFormats, 0, '', useCustomLists, evalOptions?.customSortLists, fields, pivot.calculatedFields);

  const baseRowLines = pivot.rows.length > 0
    ? flattenAxis(rowTree, pivot.rows, pivot.subtotals, collapsed, repeatLabels, pivot.reportLayout)
    : [{ kind: 'item' as const, path: [] as AxisNode[], valueIndex: 0, label: '', level: 0, hasChildren: false, collapsed: false, records: visibleRecords }];
  const baseColLines = pivot.columns.length > 0
    ? flattenAxis(colTree, pivot.columns, pivot.subtotals, collapsed, true, 'tabular')
    : [{ kind: 'item' as const, path: [] as AxisNode[], valueIndex: 0, label: '', level: 0, hasChildren: false, collapsed: false, records: visibleRecords }];

  const rowValueCount = valuesInRows && hasMultipleValues ? pivot.values.length : 1;
  const colValueCount = !valuesInRows && hasMultipleValues ? pivot.values.length : 1;
  const valuesOuter = hasMultipleValues && pivot.valuesPosition === 0 &&
    (valuesInRows ? pivot.rows.length > 0 : pivot.columns.length > 0);
  const rowCaption = pivot.rowHeaderCaption?.trim() || 'Row Labels';
  const colCaption = pivot.colHeaderCaption?.trim() || 'Column Labels';

  const collectTreeLeafRecords = (nodes: readonly AxisNode[]): PivotRecord[] => {
    const out: PivotRecord[] = [];
    for (const node of nodes) {
      if (node.children.length === 0) {
        out.push(...node.records);
      } else {
        out.push(...collectTreeLeafRecords(node.children));
      }
    }
    return out;
  };
  const rowGrandTotalRecords = pivot.rows.length > 0 ? collectTreeLeafRecords(rowTree) : visibleRecords;
  const colGrandTotalRecords = pivot.columns.length > 0 ? collectTreeLeafRecords(colTree) : visibleRecords;

  const rowLines: AxisLine[] = [...expandAxisWithValues(baseRowLines, rowValueCount, valuesInRows && valuesOuter)];
  if (pivot.grandTotals.rows && pivot.rows.length > 0) {
    const gtRows = expandAxisWithValues([{
      kind: 'grandTotal', path: [], valueIndex: 0, label: 'Grand Total', level: 0,
      hasChildren: false, collapsed: false, records: rowGrandTotalRecords,
    }], rowValueCount, valuesInRows && valuesOuter);
    rowLines.push(...gtRows);
  }

  const colLines: AxisLine[] = [...expandAxisWithValues(baseColLines, colValueCount, !valuesInRows && valuesOuter)];
  if (pivot.grandTotals.columns && pivot.columns.length > 0) {
    const gtCols = expandAxisWithValues([{
      kind: 'grandTotal', path: [], valueIndex: 0, label: 'Grand Total', level: 0,
      hasChildren: false, collapsed: false, records: colGrandTotalRecords,
    }], colValueCount, !valuesInRows && valuesOuter);
    colLines.push(...gtCols);
  }

  const rowTotalColIndex = colLines.findIndex(line => line.kind === 'grandTotal');
  const colTotalRowIndex = rowLines.findIndex(line => line.kind === 'grandTotal');

  // Precompute raw aggregation matrix (rowLines × colLines) and record buckets for drill-down.
  const bucketMatrix: (readonly PivotRecord[])[][] = rowLines.map(rLine => {
    const rowEmptyGroup = rLine.kind === 'item' && rLine.records.length === 0;
    return colLines.map(cLine => {
      if (rowEmptyGroup || (cLine.kind === 'item' && cLine.records.length === 0)) return [];
      const rowBucket = pivot.rows.length > 0 ? rLine.records : visibleRecords;
      const colBucket = pivot.columns.length > 0 ? cLine.records : visibleRecords;
      return pivot.rows.length > 0 && pivot.columns.length > 0
        ? intersectRecords(rowBucket, colBucket)
        : (pivot.rows.length > 0 ? rowBucket : colBucket);
    });
  });

  const rawMatrix: RawValue[][] = rowLines.map((rLine, rIdx) =>
    colLines.map((cLine, cIdx) => {
      if (pivot.values.length === 0) return { kind: 'blank' };
      const bucket = bucketMatrix[rIdx]![cIdx]!;
      if (bucket.length === 0) return { kind: 'blank' };
      const valueIndex = valuesInRows ? rLine.valueIndex : cLine.valueIndex;
      const valueField = pivot.values[valueIndex];
      if (!valueField) return { kind: 'blank' };
      return summarizeBucket(bucket, valueField, fields, pivot.calculatedFields);
    }),
  );

  const displayMatrix: RawValue[][] = rawMatrix.map((rowArr, rIdx) =>
    rowArr.map((_, cIdx) => {
      const valueIndex = valuesInRows ? rowLines[rIdx]!.valueIndex : colLines[cIdx]!.valueIndex;
      const vf = pivot.values[valueIndex];
      if (!vf || !vf.showValuesAs || vf.showValuesAs === 'none') return rawMatrix[rIdx]![cIdx]!;
      return resolveShowValuesAs(vf.showValuesAs, rawMatrix, rowLines, colLines, rIdx, cIdx,
        rowTotalColIndex >= 0 ? rowTotalColIndex : undefined,
        colTotalRowIndex >= 0 ? colTotalRowIndex : undefined, vf);
    }),
  );

  const labelColCount = pivot.rows.length === 0 && !(valuesInRows && hasMultipleValues)
    ? 0
    : pivot.reportLayout === 'compact'
      ? 1
      : pivot.rows.length + (valuesInRows && hasMultipleValues ? 1 : 0);
  const dataStartCol = labelColCount;

  const hasColumnHierarchy = pivot.columns.length > 0;
  const hasColValuesBand = hasColumnHierarchy && !valuesInRows && hasMultipleValues;
  const showStandaloneValuesRow = !hasColumnHierarchy && !valuesInRows && hasMultipleValues && showFieldHeaders && !hideValuesRow;
  const colHeaderRows = hasColumnHierarchy
    ? Math.max(1, pivot.columns.length) + (hasColValuesBand ? 1 : 0)
    : 1;
  const singleValueBannerOccupied = pivot.values.length === 1 && hasColumnHierarchy && labelColCount > 0;
  if (singleValueBannerOccupied) {
    const vf = pivot.values[0]!;
    cells.push({
      rowOffset: rowCursor, colOffset: 0,
      content: { kind: 'text', value: vf.customName ?? defaultPivotValueLabel(vf.fieldName, vf.aggregation) },
      style: headerStyle, role: 'header', fieldName: vf.fieldName, valueFieldId: vf.id,
    });
  }
  const headerBannerRow = rowCursor;
  if ((hasColumnHierarchy && showFieldHeaders) || showStandaloneValuesRow) {
    const colField = pivot.columns[0]?.fieldName;
    cells.push({
      rowOffset: headerBannerRow, colOffset: dataStartCol,
      content: { kind: 'text', value: showStandaloneValuesRow ? 'Values' : colCaption },
      style: headerStyle, role: 'header', ...(colField && { fieldName: colField }),
    });
  }
  const rowHeaderRowOffset = hasColumnHierarchy
    ? (showFieldHeaders ? rowCursor + colHeaderRows : rowCursor + colHeaderRows - 1)
    : (showStandaloneValuesRow ? rowCursor + 1 : rowCursor);
  if (headerBannerRow < rowHeaderRowOffset && ((hasColumnHierarchy && showFieldHeaders) || showStandaloneValuesRow)) {
    for (let col = dataStartCol + 1; col < dataStartCol + colLines.length; col++) {
      cells.push({
        rowOffset: headerBannerRow, colOffset: col,
        content: { kind: 'blank' },
        style: headerStyle, role: 'header',
      });
    }
  }
  if (headerBannerRow < rowHeaderRowOffset && (singleValueBannerOccupied || (hasColumnHierarchy && showFieldHeaders) || showStandaloneValuesRow)) {
    for (let r = headerBannerRow; r < rowHeaderRowOffset; r++) {
      const fillStart = r === headerBannerRow && singleValueBannerOccupied ? 1 : 0;
      for (let col = fillStart; col < dataStartCol; col++) {
        cells.push({
          rowOffset: r, colOffset: col,
          content: { kind: 'blank' },
          style: headerStyle, role: 'header',
        });
      }
    }
  }
  if (labelColCount > 0) {
    if (pivot.reportLayout === 'compact') {
      const skipTopLeftSingleValue = singleValueBannerOccupied && rowHeaderRowOffset === rowCursor;
      if (!skipTopLeftSingleValue) {
        const vf0 = pivot.rows.length === 0 ? pivot.values[0] : undefined;
        const text = showFieldHeaders
          ? (pivot.rows.length > 0
            ? rowCaption
            : (valuesInRows && hasMultipleValues
              ? (pivot.rowHeaderCaption?.trim() || 'Values')
              : (pivot.values[0]?.customName ?? pivot.name)))
          : '';
        cells.push({
          rowOffset: rowHeaderRowOffset, colOffset: 0,
          content: { kind: 'text', value: text },
          style: headerStyle, role: 'header',
          ...(pivot.rows[0] ? { fieldName: pivot.rows[0].fieldName } : vf0 ? { fieldName: vf0.fieldName, valueFieldId: vf0.id } : {}),
        });
      }
    } else {
      const valueColOffset = valuesInRows && valuesOuter ? 0 : labelColCount - 1;
      const rowColStart = valuesInRows && valuesOuter ? 1 : 0;
      if (valuesInRows && hasMultipleValues && valuesOuter) {
        cells.push({
          rowOffset: rowHeaderRowOffset, colOffset: valueColOffset,
          content: { kind: 'text', value: showFieldHeaders && !hideValuesRow ? 'Values' : '' },
          style: headerStyle, role: 'header',
        });
      }
      for (let i = 0; i < Math.max(1, pivot.rows.length); i++) {
        if (i === 0 && !valuesOuter && singleValueBannerOccupied && rowHeaderRowOffset === rowCursor) continue;
        cells.push({
          rowOffset: rowHeaderRowOffset, colOffset: rowColStart + i,
          content: { kind: 'text', value: showFieldHeaders ? (pivot.rows[i]?.fieldName ?? rowCaption) : '' },
          style: headerStyle, role: 'header', ...(pivot.rows[i] && { fieldName: pivot.rows[i]!.fieldName }),
        });
      }
      if (valuesInRows && hasMultipleValues && !valuesOuter) {
        cells.push({
          rowOffset: rowHeaderRowOffset, colOffset: valueColOffset,
          content: { kind: 'text', value: showFieldHeaders && !hideValuesRow ? 'Values' : '' },
          style: headerStyle, role: 'header',
        });
      }
    }
  }

  const colLabelStartRow = hasColumnHierarchy ? (showFieldHeaders ? rowCursor + 1 : rowCursor) : rowHeaderRowOffset;
  const axisPathKey = (line: AxisLine): string => {
    if (line.kind === 'grandTotal') return '$GT';
    const base = line.path.map(n => `${n.fieldName}=${n.item.label.toLowerCase()}`).join('|');
    return line.kind === 'subtotal' ? `${base}|#SUB` : base;
  };
  const colHeaderToggleStyle: CellStyle = showButtons ? { ...headerStyle, alignment: 'left', indent: 1 } : headerStyle;
  const seenColParents = new Set<string>();
  for (let c = 0; c < colLines.length; c++) {
    const colLine = colLines[c]!;
    const colIndex = dataStartCol + c;
    if (colLine.kind === 'grandTotal') {
      const gtVf = hasMultipleValues && !valuesInRows ? pivot.values[colLine.valueIndex] : undefined;
      const text = gtVf
        ? `Total ${gtVf.customName ?? defaultPivotValueLabel(gtVf.fieldName, gtVf.aggregation)}`
        : 'Grand Total';
      const gtRow = hasColValuesBand ? colLabelStartRow : rowHeaderRowOffset;
      for (let r = colLabelStartRow; r < gtRow; r++) {
        cells.push({
          rowOffset: r,
          colOffset: colIndex,
          content: { kind: 'blank' },
          style: headerStyle, role: 'grandTotal',
          ...(gtVf && { fieldName: gtVf.fieldName, valueFieldId: gtVf.id }),
        });
      }
      cells.push({
        rowOffset: gtRow,
        colOffset: colIndex,
        content: { kind: 'text', value: text },
        style: headerStyle, role: 'grandTotal',
        ...(gtVf && { fieldName: gtVf.fieldName, valueFieldId: gtVf.id }),
        formatKey: `colLabel:${colLine.kind}:${colLine.level ?? 0}:${axisPathKey(colLine)}:${colLine.valueIndex}`,
      });
      if (hasColValuesBand) {
        for (let r = gtRow + 1; r <= rowHeaderRowOffset; r++) {
          cells.push({
            rowOffset: r,
            colOffset: colIndex,
            content: { kind: 'blank' },
            style: headerStyle, role: 'grandTotal',
            ...(gtVf && { fieldName: gtVf.fieldName, valueFieldId: gtVf.id }),
          });
        }
      }
      continue;
    }
    if (hasColumnHierarchy && hasColValuesBand) {
      const colVf = pivot.values[colLine.valueIndex]!;
      const colVfLabel = colVf.customName ?? defaultPivotValueLabel(colVf.fieldName, colVf.aggregation);
      const topLabel = colLine.node ? colLine.label : '';
      const nodeLevel = colLine.level ?? 0;
      const cfName = colLine.node?.fieldName ?? pivot.columns[nodeLevel]?.fieldName;
      if (!valuesOuter) {
        if (pivot.columns.length > 1 && colLine.path.length > 1) {
          for (let lvl = 0; lvl < colLine.path.length - 1; lvl++) {
            const anc = colLine.path[lvl]!;
            const parentRow = Math.min(rowHeaderRowOffset, colLabelStartRow + lvl);
            const firstSeen = !seenColParents.has(anc.key);
            if (firstSeen) seenColParents.add(anc.key);
            const attachColCollapse = firstSeen && anc.children.length > 0 && pivot.columns.length > lvl + 1;
            cells.push({
              rowOffset: parentRow,
              colOffset: colIndex,
              content: firstSeen ? { kind: 'text', value: anc.item.displayLabel } : { kind: 'blank' },
              style: attachColCollapse ? colHeaderToggleStyle : headerStyle,
              role: 'colLabel',
              ...(attachColCollapse && { collapsibleKey: anc.key, collapsed: false }),
              fieldName: anc.fieldName,
              formatKey: `colLabel:parent:${lvl}:${anc.key}:${colLine.valueIndex}`,
            });
          }
        }
        const nodeRow = Math.min(rowHeaderRowOffset, colLabelStartRow + nodeLevel);
        const nodeDedupKey = colLine.kind === 'subtotal'
          ? `sub:${colLine.node?.key ?? colLine.label}`
          : (colLine.node?.key ?? `col:${c}`);
        const firstSeenNode = !seenColParents.has(nodeDedupKey);
        if (firstSeenNode) seenColParents.add(nodeDedupKey);
        const attachNodeCollapse = firstSeenNode && colLine.collapsibleKey !== undefined;
        cells.push({
          rowOffset: nodeRow,
          colOffset: colIndex,
          content: firstSeenNode ? { kind: 'text', value: topLabel } : { kind: 'blank' },
          style: attachNodeCollapse ? colHeaderToggleStyle : headerStyle,
          role: 'colLabel',
          ...(attachNodeCollapse && { collapsibleKey: colLine.collapsibleKey, collapsed: colLine.collapsed }),
          ...(cfName && { fieldName: cfName }),
          formatKey: `colLabel:${colLine.kind}:${nodeLevel}:${axisPathKey(colLine)}:${colLine.valueIndex}`,
        });
        for (let r = nodeRow + 1; r < rowHeaderRowOffset; r++) {
          cells.push({
            rowOffset: r,
            colOffset: colIndex,
            content: { kind: 'blank' },
            style: headerStyle,
            role: 'colLabel',
            ...(cfName && { fieldName: cfName }),
          });
        }
        cells.push({
          rowOffset: rowHeaderRowOffset,
          colOffset: colIndex,
          content: { kind: 'text', value: colVfLabel },
          style: headerStyle,
          role: 'colLabel',
          fieldName: colVf.fieldName,
          valueFieldId: colVf.id,
          formatKey: `colLabel:val:${axisPathKey(colLine)}:${colLine.valueIndex}`,
        });
      } else {
        const valOuterKey = `valOuter:${colLine.valueIndex}`;
        const firstSeenVal = !seenColParents.has(valOuterKey);
        if (firstSeenVal) seenColParents.add(valOuterKey);
        cells.push({
          rowOffset: colLabelStartRow,
          colOffset: colIndex,
          content: firstSeenVal ? { kind: 'text', value: colVfLabel } : { kind: 'blank' },
          style: headerStyle,
          role: 'colLabel',
          fieldName: colVf.fieldName,
          valueFieldId: colVf.id,
          formatKey: `colLabel:valOuter:${colLine.valueIndex}`,
        });
        if (pivot.columns.length > 1 && colLine.path.length > 1) {
          for (let lvl = 0; lvl < colLine.path.length - 1; lvl++) {
            const anc = colLine.path[lvl]!;
            const parentRow = Math.min(rowHeaderRowOffset, colLabelStartRow + 1 + lvl);
            const ancKey = `val:${colLine.valueIndex}:${anc.key}`;
            const firstSeen = !seenColParents.has(ancKey);
            if (firstSeen) seenColParents.add(ancKey);
            const attachColCollapse = firstSeen && anc.children.length > 0 && pivot.columns.length > lvl + 1;
            cells.push({
              rowOffset: parentRow,
              colOffset: colIndex,
              content: firstSeen ? { kind: 'text', value: anc.item.displayLabel } : { kind: 'blank' },
              style: attachColCollapse ? colHeaderToggleStyle : headerStyle,
              role: 'colLabel',
              ...(attachColCollapse && { collapsibleKey: anc.key, collapsed: false }),
              fieldName: anc.fieldName,
              formatKey: `colLabel:parent:${lvl}:${anc.key}:${colLine.valueIndex}`,
            });
          }
        }
        const nodeRow = Math.min(rowHeaderRowOffset, colLabelStartRow + 1 + nodeLevel);
        const attachNodeCollapse = colLine.collapsibleKey !== undefined;
        cells.push({
          rowOffset: nodeRow,
          colOffset: colIndex,
          content: { kind: 'text', value: topLabel },
          style: attachNodeCollapse ? colHeaderToggleStyle : headerStyle,
          role: 'colLabel',
          ...(attachNodeCollapse && { collapsibleKey: colLine.collapsibleKey, collapsed: colLine.collapsed }),
          ...(cfName && { fieldName: cfName }),
          formatKey: `colLabel:${colLine.kind}:${nodeLevel}:${axisPathKey(colLine)}:${colLine.valueIndex}`,
        });
        for (let r = nodeRow + 1; r <= rowHeaderRowOffset; r++) {
          cells.push({
            rowOffset: r,
            colOffset: colIndex,
            content: { kind: 'blank' },
            style: headerStyle,
            role: 'colLabel',
            ...(cfName && { fieldName: cfName }),
          });
        }
      }
    } else if (hasColumnHierarchy) {
      if (pivot.columns.length > 1 && colLine.path.length > 1) {
        for (let lvl = 0; lvl < colLine.path.length - 1; lvl++) {
          const anc = colLine.path[lvl]!;
          const parentRow = Math.min(rowHeaderRowOffset, colLabelStartRow + lvl);
          const firstSeen = !seenColParents.has(anc.key);
          if (firstSeen) seenColParents.add(anc.key);
          const attachColCollapse = firstSeen && anc.children.length > 0 && pivot.columns.length > lvl + 1;
          cells.push({
            rowOffset: parentRow,
            colOffset: colIndex,
            content: firstSeen ? { kind: 'text', value: anc.item.displayLabel } : { kind: 'blank' },
            style: attachColCollapse ? colHeaderToggleStyle : headerStyle,
            role: 'colLabel',
            ...(attachColCollapse && { collapsibleKey: anc.key, collapsed: false }),
            fieldName: anc.fieldName,
            formatKey: `colLabel:parent:${lvl}:${anc.key}:${colLine.valueIndex}`,
          });
        }
      }
      const topLabel = colLine.node ? colLine.label : '';
      const rowPos = Math.min(rowHeaderRowOffset, colLabelStartRow + (colLine.level ?? 0));
      const cfName = colLine.node?.fieldName ?? pivot.columns[colLine.level ?? 0]?.fieldName;
      const colVf = !valuesInRows && hasMultipleValues ? pivot.values[colLine.valueIndex] : undefined;
      const colVfLabel = colVf ? (colVf.customName ?? defaultPivotValueLabel(colVf.fieldName, colVf.aggregation)) : undefined;
      const attachNodeCollapse = colLine.collapsibleKey !== undefined;
      cells.push({
        rowOffset: rowPos, colOffset: colIndex,
        content: { kind: 'text', value: colVf && colVfLabel
          ? (valuesOuter ? `${colVfLabel} - ${topLabel}` : `${topLabel} - ${colVfLabel}`)
          : topLabel },
        style: attachNodeCollapse ? colHeaderToggleStyle : headerStyle, role: 'colLabel',
        ...(attachNodeCollapse && { collapsibleKey: colLine.collapsibleKey, collapsed: colLine.collapsed }),
        ...(cfName && { fieldName: cfName }),
        ...(colVf && { valueFieldId: colVf.id }),
        formatKey: `colLabel:${colLine.kind}:${colLine.level ?? 0}:${axisPathKey(colLine)}:${colLine.valueIndex}`,
      });
      for (let r = rowPos + 1; r <= rowHeaderRowOffset; r++) {
        cells.push({
          rowOffset: r,
          colOffset: colIndex,
          content: { kind: 'blank' },
          style: headerStyle,
          role: 'colLabel',
          ...(cfName && { fieldName: cfName }),
        });
      }
    } else if (hasMultipleValues && !valuesInRows) {
      const vf = pivot.values[colLine.valueIndex]!;
      cells.push({
        rowOffset: rowHeaderRowOffset, colOffset: colIndex,
        content: { kind: 'text', value: vf.customName ?? defaultPivotValueLabel(vf.fieldName, vf.aggregation) },
        style: headerStyle, role: 'colLabel', fieldName: vf.fieldName, valueFieldId: vf.id,
        formatKey: `header:${colIndex}:${vf.id}`,
      });
    } else if (pivot.values.length === 1) {
      const vf = pivot.values[0]!;
      cells.push({
        rowOffset: rowHeaderRowOffset, colOffset: colIndex,
        content: { kind: 'text', value: vf.customName ?? defaultPivotValueLabel(vf.fieldName, vf.aggregation) },
        style: headerStyle, role: 'header', fieldName: vf.fieldName, valueFieldId: vf.id,
        formatKey: `header:${colIndex}:${vf.id}`,
      });
    }
  }
  if (mergeLabels && hasColumnHierarchy && colLines.length > 1) {
    if (hasColValuesBand && !valuesOuter) {
      for (let lvl = 0; lvl < pivot.columns.length; lvl++) {
        let runStart = 0;
        while (runStart < colLines.length) {
          const line = colLines[runStart]!;
          const key = line.path[lvl]?.key;
          if (!key || line.kind === 'grandTotal') {
            runStart++;
            continue;
          }
          let runEnd = runStart + 1;
          while (
            runEnd < colLines.length &&
            colLines[runEnd]!.kind !== 'grandTotal' &&
            colLines[runEnd]!.path[lvl]?.key === key
          ) {
            runEnd++;
          }
          if (runEnd - runStart > 1) {
            const mergeRow = Math.min(rowHeaderRowOffset, colLabelStartRow + lvl);
            merges.push({
              rowOffset: mergeRow,
              colOffset: dataStartCol + runStart,
              rows: 1,
              columns: runEnd - runStart,
            });
            const anchorIdx = cells.findIndex(c => c.rowOffset === mergeRow && c.colOffset === dataStartCol + runStart);
            if (anchorIdx >= 0) {
              const anchorCell = cells[anchorIdx]!;
              cells[anchorIdx] = { ...anchorCell, style: { ...anchorCell.style, alignment: 'center' } };
            }
          }
          runStart = runEnd;
        }
      }
    } else if (hasColValuesBand && valuesOuter) {
      let valStart = 0;
      while (valStart < colLines.length) {
        if (colLines[valStart]!.kind === 'grandTotal') {
          valStart++;
          continue;
        }
        const vi = colLines[valStart]!.valueIndex;
        let valEnd = valStart + 1;
        while (
          valEnd < colLines.length &&
          colLines[valEnd]!.kind !== 'grandTotal' &&
          colLines[valEnd]!.valueIndex === vi
        ) {
          valEnd++;
        }
        if (valEnd - valStart > 1) {
          merges.push({
            rowOffset: colLabelStartRow,
            colOffset: dataStartCol + valStart,
            rows: 1,
            columns: valEnd - valStart,
          });
          const anchorIdx = cells.findIndex(c => c.rowOffset === colLabelStartRow && c.colOffset === dataStartCol + valStart);
          if (anchorIdx >= 0) {
            const anchorCell = cells[anchorIdx]!;
            cells[anchorIdx] = { ...anchorCell, style: { ...anchorCell.style, alignment: 'center' } };
          }
        }
        valStart = valEnd;
      }
      for (let lvl = 0; lvl < Math.max(0, pivot.columns.length - 1); lvl++) {
        let runStart = 0;
        while (runStart < colLines.length) {
          const line = colLines[runStart]!;
          const key = line.path[lvl]?.key;
          if (!key || line.kind === 'grandTotal') {
            runStart++;
            continue;
          }
          let runEnd = runStart + 1;
          while (
            runEnd < colLines.length &&
            colLines[runEnd]!.kind !== 'grandTotal' &&
            colLines[runEnd]!.valueIndex === line.valueIndex &&
            colLines[runEnd]!.path[lvl]?.key === key
          ) {
            runEnd++;
          }
          if (runEnd - runStart > 1) {
            const mergeRow = Math.min(rowHeaderRowOffset, colLabelStartRow + 1 + lvl);
            merges.push({
              rowOffset: mergeRow,
              colOffset: dataStartCol + runStart,
              rows: 1,
              columns: runEnd - runStart,
            });
            const anchorIdx = cells.findIndex(c => c.rowOffset === mergeRow && c.colOffset === dataStartCol + runStart);
            if (anchorIdx >= 0) {
              const anchorCell = cells[anchorIdx]!;
              cells[anchorIdx] = { ...anchorCell, style: { ...anchorCell.style, alignment: 'center' } };
            }
          }
          runStart = runEnd;
        }
      }
    } else {
      for (let lvl = 0; lvl < Math.max(0, pivot.columns.length - 1); lvl++) {
        let runStart = 0;
        while (runStart < colLines.length) {
          const key = colLines[runStart]!.path[lvl]?.key;
          if (!key || colLines[runStart]!.kind === 'grandTotal') {
            runStart++;
            continue;
          }
          let runEnd = runStart + 1;
          while (
            runEnd < colLines.length &&
            colLines[runEnd]!.kind !== 'grandTotal' &&
            colLines[runEnd]!.path[lvl]?.key === key
          ) {
            runEnd++;
          }
          if (runEnd - runStart > 1) {
            const mergeRow = Math.min(rowHeaderRowOffset, colLabelStartRow + lvl);
            merges.push({
              rowOffset: mergeRow,
              colOffset: dataStartCol + runStart,
              rows: 1,
              columns: runEnd - runStart,
            });
            const anchorCell = cells.find(c => c.rowOffset === mergeRow && c.colOffset === dataStartCol + runStart);
            if (anchorCell) {
              const idx = cells.indexOf(anchorCell);
              cells[idx] = { ...anchorCell, style: { ...anchorCell.style, alignment: 'center' } };
            }
          }
          runStart = runEnd;
        }
      }
    }
  }

  let dataRowCursor = rowHeaderRowOffset + 1;
  const maxColCount = dataStartCol + Math.max(1, colLines.length);
  const seenTabularParents = new Set<string>();

  const dataRowLineIndex = new Map<number, number>();
  for (let r = 0; r < rowLines.length; r++) {
    const rLine = rowLines[r]!;
    dataRowLineIndex.set(dataRowCursor, r);
    const isGrandTotalRow = rLine.kind === 'grandTotal';
    const isSubtotalRow = rLine.kind === 'subtotal';
    const isTotalRow = isSubtotalRow || isGrandTotalRow;
    const isRowHeaderRow = !isTotalRow && styleOptions.rowHeaders && (rLine.hasChildren || (rLine.level === 0 && pivot.rows.length > 1));
    const isSingleLevelRowHeader = !isTotalRow && styleOptions.rowHeaders && pivot.rows.length === 1 && Boolean(palette.shadeSingleLevelRowHeaders);
    const rowBand = !isTotalRow && styleOptions.bandedRows && r % 2 === 1;
    const rowRole: 'grandTotal' | 'subtotal' | 'rowHeader' | 'band' | 'plain' = isGrandTotalRow
      ? 'grandTotal'
      : isSubtotalRow
        ? 'subtotal'
        : isRowHeaderRow
          ? 'rowHeader'
          : rowBand
            ? 'band'
            : 'plain';
    if (valuesInRows && valuesOuter && rLine.kind !== 'grandTotal') {
      const prevLine = r > 0 ? rowLines[r - 1] : undefined;
      if (!prevLine || prevLine.kind === 'grandTotal' || prevLine.valueIndex !== rLine.valueIndex) {
        const groupVf = pivot.values[rLine.valueIndex]!;
        const groupLabel = groupVf.customName ?? defaultPivotValueLabel(groupVf.fieldName, groupVf.aggregation);
        if (pivot.reportLayout === 'compact') {
          const visual = resolveBodyVisual('rowHeader');
          cells.push({
            rowOffset: dataRowCursor, colOffset: 0,
            content: { kind: 'text', value: groupLabel },
            style: { ...visual, bold: true },
            role: 'rowLabel',
            fieldName: groupVf.fieldName,
            valueFieldId: groupVf.id,
            formatKey: `rowLabel:valuesOuter:${groupVf.id}`,
          });
          for (let c = 0; c < colLines.length; c++) {
            cells.push({
              rowOffset: dataRowCursor, colOffset: dataStartCol + c,
              content: { kind: 'blank' },
              ...(visual ? { style: visual } : {}),
              role: 'rowLabel',
            });
          }
          dataRowCursor++;
        }
      }
    }
    const isOuterCompactChild = valuesInRows && valuesOuter && pivot.reportLayout === 'compact' && rLine.kind !== 'grandTotal';
    const isOuterGrandTotal = valuesInRows && valuesOuter && rLine.kind === 'grandTotal';
    const isValuesOnlyRow = pivot.rows.length === 0 && valuesInRows && hasMultipleValues && rLine.kind !== 'grandTotal';
    const valueSuffix = valuesInRows && hasMultipleValues && !isOuterCompactChild && !isValuesOnlyRow && pivot.values[rLine.valueIndex]
      ? ` (${pivot.values[rLine.valueIndex]!.customName ?? pivot.values[rLine.valueIndex]!.fieldName})`
      : '';
    if (labelColCount > 0) {
      if (pivot.reportLayout === 'compact') {
        const hasHierarchyButtons = showButtons && pivot.rows.length > 1;
        const indent = rLine.kind === 'grandTotal' ? 0 : rLine.level * compactIndent + (hasHierarchyButtons ? 1 : 0) + (isOuterCompactChild ? 1 : 0);
        const rowBold = isTotalRow || (styleOptions.rowHeaders && (rLine.level === 0 && pivot.rows.length > 1 || rLine.hasChildren));
        const visual = resolveBodyVisual(
          isGrandTotalRow
            ? 'grandTotal'
            : isSubtotalRow
              ? 'subtotal'
              : (isRowHeaderRow || isSingleLevelRowHeader)
                ? 'rowHeader'
                : rowBand
                  ? 'band'
                  : 'plain',
        );
        const cellStyle: CellStyle | undefined = (rowBold || visual || indent > 0)
          ? {
            ...visual,
            ...(rowBold && { bold: true }),
            ...(indent > 0 && { alignment: 'left', indent }),
          }
          : undefined;
        const compactFieldName = rLine.kind !== 'grandTotal'
          ? (rLine.node?.fieldName ?? rLine.path[rLine.level]?.fieldName ?? pivot.rows[rLine.level]?.fieldName)
          : undefined;
        const gtVf = isOuterGrandTotal ? pivot.values[rLine.valueIndex] : undefined;
        const valOnlyVf = isValuesOnlyRow ? pivot.values[rLine.valueIndex] : undefined;
        const text = gtVf
          ? `Total ${gtVf.customName ?? defaultPivotValueLabel(gtVf.fieldName, gtVf.aggregation)}`
          : valOnlyVf
            ? (valOnlyVf.customName ?? defaultPivotValueLabel(valOnlyVf.fieldName, valOnlyVf.aggregation))
            : `${rLine.label}${valueSuffix}`;
        cells.push({
          rowOffset: dataRowCursor, colOffset: 0,
          content: { kind: 'text', value: text },
          ...(cellStyle && { style: cellStyle }),
          role: rLine.kind === 'grandTotal' ? 'grandTotal' : rLine.kind === 'subtotal' ? 'subtotal' : 'rowLabel',
          indent: rLine.level,
          ...(rLine.collapsibleKey !== undefined && { collapsibleKey: rLine.collapsibleKey, collapsed: rLine.collapsed }),
          ...(compactFieldName && { fieldName: compactFieldName }),
          formatKey: `rowLabel:${rLine.kind}:${rLine.level}:${axisPathKey(rLine)}:${rLine.valueIndex}`,
        });
      } else {
        const rowColStart = valuesInRows && valuesOuter ? 1 : 0;
        const valueColOffset = valuesInRows && valuesOuter ? 0 : labelColCount - 1;
        if (valuesInRows && hasMultipleValues && valuesOuter) {
          const prevLine = r > 0 ? rowLines[r - 1] : undefined;
          const showValLabel = !prevLine || prevLine.valueIndex !== rLine.valueIndex || repeatLabels;
          const vf = pivot.values[rLine.valueIndex]!;
          const visual = resolveBodyVisual(rowRole);
          cells.push({
            rowOffset: dataRowCursor, colOffset: valueColOffset,
            content: showValLabel
              ? { kind: 'text', value: vf.customName ?? defaultPivotValueLabel(vf.fieldName, vf.aggregation) }
              : { kind: 'blank' },
            ...(visual ? { style: visual } : {}),
            role: 'rowLabel', fieldName: vf.fieldName, valueFieldId: vf.id,
          });
        }
        for (let lvl = 0; lvl < Math.max(1, pivot.rows.length); lvl++) {
          let atLevel = '';
          let attachCollapse: { collapsibleKey: string; collapsed: boolean } | undefined;
          if (rLine.kind === 'grandTotal') {
            atLevel = lvl === 0 ? 'Grand Total' : '';
          } else if (pivot.reportLayout === 'tabular') {
            if (rLine.kind === 'subtotal') {
              atLevel = lvl === rLine.level ? rLine.label : '';
            } else if (lvl === rLine.level) {
              atLevel = rLine.label;
              if (rLine.collapsibleKey !== undefined) {
                attachCollapse = { collapsibleKey: rLine.collapsibleKey, collapsed: rLine.collapsed };
              }
            } else if (lvl < rLine.level && rLine.path[lvl]) {
              const anc = rLine.path[lvl]!;
              const firstSeen = !seenTabularParents.has(anc.key);
              if (firstSeen) {
                seenTabularParents.add(anc.key);
                atLevel = anc.item.displayLabel;
                if (anc.children.length > 0 && pivot.rows.length > lvl + 1) {
                  attachCollapse = { collapsibleKey: anc.key, collapsed: false };
                }
              } else if (repeatLabels) {
                atLevel = anc.item.displayLabel;
              }
            }
          } else {
            atLevel = lvl === rLine.level
              ? rLine.label
              : (repeatLabels && rLine.path[lvl] ? rLine.path[lvl]!.item.displayLabel : '');
            if (lvl === rLine.level && rLine.collapsibleKey !== undefined) {
              attachCollapse = { collapsibleKey: rLine.collapsibleKey, collapsed: rLine.collapsed };
            }
          }
          if (atLevel !== '' || lvl === 0 || isTotalRow || isRowHeaderRow || palette.plainFill !== undefined || rowBand) {
            const rowBold = isTotalRow || (styleOptions.rowHeaders && lvl === 0 && atLevel !== '');
            const indent = showButtons && attachCollapse ? 1 : 0;
            const visual = resolveBodyVisual(
              isGrandTotalRow
                ? 'grandTotal'
                : isSubtotalRow
                  ? 'subtotal'
                  : (isRowHeaderRow || (isSingleLevelRowHeader && lvl === 0))
                    ? 'rowHeader'
                    : rowBand
                      ? 'band'
                      : 'plain',
            );
            const cellStyle: CellStyle | undefined = (rowBold || visual || indent > 0)
              ? {
                ...visual,
                ...(rowBold && { bold: true }),
                ...(indent > 0 && { alignment: 'left', indent }),
              }
              : undefined;
            const rowFieldAtLevel = rLine.kind !== 'grandTotal' ? pivot.rows[lvl]?.fieldName : undefined;
            cells.push({
              rowOffset: dataRowCursor, colOffset: rowColStart + lvl,
              content: atLevel !== '' ? { kind: 'text', value: atLevel } : lvl === 0 ? { kind: 'text', value: '' } : { kind: 'blank' },
              ...(cellStyle && { style: cellStyle }),
              role: rLine.kind === 'grandTotal' ? 'grandTotal' : rLine.kind === 'subtotal' ? 'subtotal' : 'rowLabel',
              ...attachCollapse,
              ...(rowFieldAtLevel && { fieldName: rowFieldAtLevel }),
              formatKey: `rowLabel:${rLine.kind}:${lvl}:${axisPathKey(rLine)}:${rLine.valueIndex}`,
            });
          }
        }
        if (valuesInRows && hasMultipleValues && !valuesOuter) {
          const vf = pivot.values[rLine.valueIndex]!;
          const visual = resolveBodyVisual(rowRole);
          cells.push({
            rowOffset: dataRowCursor, colOffset: valueColOffset,
            content: { kind: 'text', value: vf.customName ?? defaultPivotValueLabel(vf.fieldName, vf.aggregation) },
            ...(visual ? { style: visual } : {}),
            role: 'rowLabel', fieldName: vf.fieldName, valueFieldId: vf.id,
          });
        }
      }
    }

    const isParentHeaderOnly = rLine.kind === 'item' && rLine.hasChildren;
    for (let c = 0; c < colLines.length; c++) {
      const cLine = colLines[c]!;
      const valueIndex = valuesInRows ? rLine.valueIndex : cLine.valueIndex;
      const vf = pivot.values[valueIndex];
      const cellVal = displayMatrix[r]![c]!;
      const isTotal = !isParentHeaderOnly && (isTotalRow || cLine.kind === 'grandTotal' || cLine.kind === 'subtotal');
      const isColTotal = !isParentHeaderOnly && (cLine.kind === 'grandTotal' || cLine.kind === 'subtotal');
      const colBand = !isTotal && !isColTotal && !isParentHeaderOnly && styleOptions.bandedColumns && c % 2 === 1;
      const cellRole: 'grandTotal' | 'subtotal' | 'rowHeader' | 'band' | 'plain' = isParentHeaderOnly
        ? (isRowHeaderRow ? 'rowHeader' : (rowBand || colBand ? 'band' : 'plain'))
        : isGrandTotalRow
          ? 'grandTotal'
          : isSubtotalRow
            ? 'subtotal'
            : isRowHeaderRow
              ? 'rowHeader'
              : (rowBand || colBand)
                ? 'band'
                : 'plain';
      const visual = resolveBodyVisual(cellRole);
      const cellBold = !isParentHeaderOnly && (isGrandTotalRow || isSubtotalRow || isColTotal);
      const explicitFmt = vf?.numberFormat;
      const numFmt = isParentHeaderOnly
        ? undefined
        : explicitFmt !== undefined
          ? (/^general$/iu.test(explicitFmt) ? undefined : explicitFmt)
          : (vf?.showValuesAs?.startsWith('percent') ? '0.00%' : undefined);
      const style: CellStyle | undefined = visual || numFmt || cellBold
        ? {
          ...visual,
          ...(cellBold && { bold: true }),
          ...(numFmt && { numberFormat: numFmt }),
        }
        : undefined;
      const { content, cache } = contentAndCache(cellVal);
      const isErrorReplaced = cache?.kind === 'error' && showErrorCells && !isParentHeaderOnly;
      const effectiveContent: CellContent = isErrorReplaced
        ? { kind: 'text', value: pivot.errorCellText ?? '' }
        : content.kind === 'blank' && !cache && !isParentHeaderOnly && pivot.values.length > 0 && showEmptyCells && pivot.emptyCellText
          ? (/^[+-]?(?:\d+\.?\d*|\.\d+)$/u.test(pivot.emptyCellText.trim())
            ? { kind: 'number', value: Number(pivot.emptyCellText.trim()) }
            : { kind: 'text', value: pivot.emptyCellText })
          : content;
      const effectiveCache = isErrorReplaced ? undefined : cache;
      if (pivot.values.length > 0) {
        dataBuckets.set(`${dataRowCursor}:${dataStartCol + c}`, bucketMatrix[r]![c]!);
      }
      if (effectiveContent.kind !== 'blank' || effectiveCache || style) {
        const tooltip = vf && effectiveContent.kind !== 'blank' && !isParentHeaderOnly
          ? {
              title: vf.customName ?? defaultPivotValueLabel(vf.fieldName, vf.aggregation),
              ...(pivot.rows.length > 0 && {
                rowLabel: rLine.kind === 'grandTotal'
                  ? 'Grand Total'
                  : rLine.path.map(n => n.item.displayLabel).join(' - '),
              }),
              ...(pivot.columns.length > 0 && {
                colLabel: cLine.kind === 'grandTotal'
                  ? 'Grand Total'
                  : cLine.path.map(n => n.item.displayLabel).join(' - '),
              }),
            }
          : undefined;
        cells.push({
          rowOffset: dataRowCursor, colOffset: dataStartCol + c,
          content: effectiveContent, ...(effectiveCache && { cache: effectiveCache }), ...(style && { style }),
          role: rLine.kind === 'grandTotal' || cLine.kind === 'grandTotal' ? 'grandTotal'
            : rLine.kind === 'subtotal' || cLine.kind === 'subtotal' ? 'subtotal' : 'data',
          ...(vf && { fieldName: vf.fieldName, valueFieldId: vf.id }),
          formatKey: `data:${axisPathKey(rLine)}::${axisPathKey(cLine)}::${vf?.id ?? ''}`,
          ...(tooltip && { tooltip }),
        });
      }
    }
    dataRowCursor++;
    const curRoot = rLine.path[0]?.key;
    const nextLine = rowLines[r + 1];
    const nextRoot = nextLine?.path[0]?.key;
    if (pivot.blankRows && curRoot !== undefined && nextLine && nextLine.kind !== 'grandTotal' && nextRoot !== curRoot) {
      dataRowCursor++;
    }
  }

  if (mergeLabels && pivot.reportLayout !== 'compact' && pivot.rows.length > 1 && rowLines.length > 1) {
    const rowColStart = valuesInRows && valuesOuter ? 1 : 0;
    const rowOffsetFor = (idx: number): number | undefined => {
      for (const [ro, li] of dataRowLineIndex) {
        if (li === idx) return ro;
      }
      return undefined;
    };
    for (let lvl = 0; lvl < pivot.rows.length - 1; lvl++) {
      let runStart = 0;
      while (runStart < rowLines.length) {
        const key = rowLines[runStart]!.path[lvl]?.key;
        if (!key || rowLines[runStart]!.kind !== 'item') {
          runStart++;
          continue;
        }
        let runEnd = runStart + 1;
        while (
          runEnd < rowLines.length &&
          rowLines[runEnd]!.kind === 'item' &&
          rowLines[runEnd]!.path[lvl]?.key === key
        ) {
          runEnd++;
        }
        const startRow = rowOffsetFor(runStart);
        const endRow = rowOffsetFor(runEnd - 1);
        if (runEnd - runStart > 1 && startRow !== undefined && endRow !== undefined && endRow >= startRow) {
          merges.push({
            rowOffset: startRow,
            colOffset: rowColStart + lvl,
            rows: endRow - startRow + 1,
            columns: 1,
          });
          const anchorIdx = cells.findIndex(c => c.rowOffset === startRow && c.colOffset === rowColStart + lvl);
          if (anchorIdx >= 0) {
            const anchorCell = cells[anchorIdx]!;
            cells[anchorIdx] = { ...anchorCell, style: { ...anchorCell.style, alignment: 'center' } };
          }
        }
        runStart = runEnd;
      }
    }
  }

  return {
    evaluation: {
      rows: Math.max(1, dataRowCursor),
      columns: Math.max(1, maxColCount),
      cells,
      ...(merges.length > 0 && { merges }),
      fields,
      recordCount: filteredRecords.length,
    },
    fieldFormats,
    rowHeaderRowOffset,
    headerBannerRow,
    labelColCount,
    dataStartCol,
    dataBuckets,
    dataRowLineIndex,
    rowLines,
    colLines,
    displayMatrix,
    valuesInRows,
    hasMultipleValues,
  };
}

export function evaluatePivotTable(
  document: WorkbookDocument,
  pivot: PivotTableDocument,
  options?: PivotEvaluationOptions,
): PivotEvaluationResult {
  return evaluatePivotInternal(document, pivot, options).evaluation;
}

export function resolvePivotHeaderCaptionTarget(
  document: WorkbookDocument,
  target: CellReference,
): { readonly pivotId: DocumentId; readonly axis: 'row' | 'column' } | undefined {
  for (const pivot of document.pivots ?? []) {
    if (pivot.target.sheetId !== target.sheetId) continue;
    if (pivot.showFieldHeaders === false) continue;
    const ext = pivot.extent;
    if (!ext || target.row < ext.row || target.row >= ext.row + ext.rows ||
      target.column < ext.column || target.column >= ext.column + ext.columns) continue;
    const internal = evaluatePivotInternal(document, pivot);
    if (pivot.columns.length > 0 &&
      target.row === pivot.target.row + internal.headerBannerRow &&
      target.column === pivot.target.column + internal.dataStartCol) {
      return { pivotId: pivot.id, axis: 'column' };
    }
    if (pivot.reportLayout === 'compact' && pivot.rows.length > 0 &&
      target.row === pivot.target.row + internal.rowHeaderRowOffset &&
      target.column === pivot.target.column) {
      return { pivotId: pivot.id, axis: 'row' };
    }
  }
  return undefined;
}

export function computePivotOverlays(
  document: WorkbookDocument,
  sheetId: DocumentId,
): readonly PivotInteractiveOverlay[] {
  const overlays: PivotInteractiveOverlay[] = [];
  for (const pivot of document.pivots ?? []) {
    if (pivot.target.sheetId !== sheetId) continue;
    const internal = evaluatePivotInternal(document, pivot);
    const { cells } = internal.evaluation;
    const toggles: PivotToggleOverlay[] = [];
    const filters: PivotFilterOverlay[] = [];

    if (pivot.showButtons !== false) {
      for (const cell of cells) {
        if (cell.collapsibleKey !== undefined) {
          const text = cell.content.kind === 'text' ? cell.content.value : cell.collapsibleKey;
          toggles.push({
            row: pivot.target.row + cell.rowOffset,
            column: pivot.target.column + cell.colOffset,
            key: cell.collapsibleKey,
            collapsed: Boolean(cell.collapsed),
            label: text,
            level: pivot.reportLayout === 'compact' ? (cell.indent ?? 0) : 0,
          });
        }
      }
    }

    if (pivot.showFieldHeaders !== false) {
      for (const cell of cells) {
        if (cell.role === 'filter' && cell.fieldName && (cell.colOffset % 3 === 1)) {
          const cfg = pivot.filters.find(f => f.fieldName === cell.fieldName);
          filters.push({
            row: pivot.target.row + cell.rowOffset,
            column: pivot.target.column + cell.colOffset,
            kind: 'reportFilter',
            fieldNames: [cell.fieldName],
            active: Boolean(cfg?.hiddenItems?.length),
            label: cell.fieldName,
          });
        }
      }

      if (pivot.rows.length > 0 && internal.labelColCount > 0) {
        if (pivot.reportLayout === 'compact') {
          const primary = pivot.rows[0]!;
          filters.push({
            row: pivot.target.row + internal.rowHeaderRowOffset,
            column: pivot.target.column,
            kind: 'rowLabel',
            fieldNames: pivot.rows.map(r => r.fieldName),
            active: pivot.rows.some(r => Boolean(r.hiddenItems?.length || r.labelFilter || r.valueFilter)),
            ...(primary.sort && { sort: primary.sort.direction }),
            label: pivot.rowHeaderCaption?.trim() || 'Row Labels',
          });
        } else {
          for (let i = 0; i < pivot.rows.length; i++) {
            const rf = pivot.rows[i]!;
            filters.push({
              row: pivot.target.row + internal.rowHeaderRowOffset,
              column: pivot.target.column + i,
              kind: 'rowLabel',
              fieldNames: [rf.fieldName],
              active: Boolean(rf.hiddenItems?.length || rf.labelFilter || rf.valueFilter),
              ...(rf.sort && { sort: rf.sort.direction }),
              label: rf.fieldName,
            });
          }
        }
      }

      if (pivot.columns.length > 0) {
        const primary = pivot.columns[0]!;
        filters.push({
          row: pivot.target.row + internal.headerBannerRow,
          column: pivot.target.column + internal.dataStartCol,
          kind: 'colLabel',
          fieldNames: pivot.columns.map(c => c.fieldName),
          active: pivot.columns.some(c => Boolean(c.hiddenItems?.length || c.labelFilter || c.valueFilter)),
          ...(primary.sort && { sort: primary.sort.direction }),
          label: pivot.colHeaderCaption?.trim() || 'Column Labels',
        });
      }
    }

    const targetSheet = document.sheets.find(s => s.id === sheetId);
    const tooltips: PivotTooltipOverlay[] = [];
    if (pivot.showTooltips !== false) {
      for (const cell of cells) {
        if (!cell.tooltip) continue;
        const row = pivot.target.row + cell.rowOffset;
        const column = pivot.target.column + cell.colOffset;
        const sheetCell = targetSheet ? findCell(targetSheet, { row, column }) : undefined;
        let valueText = '';
        if (sheetCell) {
          valueText = formatCellValue(sheetCell, sheetCell.style?.numberFormat).text;
        }
        if (!valueText) {
          if (cell.content.kind === 'number') {
            valueText = cell.style?.numberFormat
              ? formatNumber(cell.content.value, cell.style.numberFormat).text
              : String(cell.content.value);
          } else if (cell.content.kind === 'text') {
            valueText = cell.content.value;
          } else if (cell.content.kind === 'boolean') {
            valueText = cell.content.value ? 'TRUE' : 'FALSE';
          } else if (cell.cache?.kind === 'error') {
            valueText = cell.cache.value;
          }
        }
        tooltips.push({
          row,
          column,
          title: cell.tooltip.title,
          valueText,
          ...(cell.tooltip.rowLabel && { rowLabel: cell.tooltip.rowLabel }),
          ...(cell.tooltip.colLabel && { colLabel: cell.tooltip.colLabel }),
        });
      }
    }

    overlays.push({ pivotId: pivot.id, toggles, filters, ...(tooltips.length > 0 && { tooltips }) });
  }
  return overlays;
}

export function extractPivotCellDrillDown(
  document: WorkbookDocument,
  pivot: PivotTableDocument,
  target: CellReference,
): { readonly fields: readonly string[]; readonly records: readonly PivotRecord[]; readonly fieldFormats: Readonly<Record<string, string>> } | undefined {
  if (target.sheetId !== pivot.target.sheetId) return undefined;
  const rowOffset = target.row - pivot.target.row;
  const colOffset = target.column - pivot.target.column;
  if (rowOffset < 0 || colOffset < 0) return undefined;
  const internal = evaluatePivotInternal(document, pivot);
  const records = internal.dataBuckets.get(`${rowOffset}:${colOffset}`);
  if (!records) return undefined;
  return { fields: internal.evaluation.fields, records, fieldFormats: internal.fieldFormats };
}

export interface PivotCellSortContext {
  readonly rowFieldName: string | undefined;
  readonly colFieldName: string | undefined;
  readonly colScope: readonly { readonly fieldName: string; readonly itemLabel: string }[];
  readonly rowScope: readonly { readonly fieldName: string; readonly itemLabel: string }[];
  readonly colScopeLabel: string;
  readonly rowScopeLabel: string;
  readonly valueField: PivotValueField;
  readonly valueLabel: string;
  readonly canSortTopToBottom: boolean;
  readonly canSortLeftToRight: boolean;
}

export function resolvePivotCellSortContext(
  document: WorkbookDocument,
  pivot: PivotTableDocument,
  target: CellReference,
): PivotCellSortContext | undefined {
  if (target.sheetId !== pivot.target.sheetId) return undefined;
  if (pivot.values.length === 0) return undefined;
  const rowOffset = target.row - pivot.target.row;
  const colOffset = target.column - pivot.target.column;
  if (rowOffset < 0 || colOffset < 0) return undefined;
  const internal = evaluatePivotInternal(document, pivot);
  const rIdx = internal.dataRowLineIndex.get(rowOffset);
  const cIdx = colOffset - internal.dataStartCol;
  if (rIdx === undefined || cIdx < 0 || cIdx >= internal.colLines.length) return undefined;
  const rLine = internal.rowLines[rIdx]!;
  const cLine = internal.colLines[cIdx]!;
  const valueIndex = internal.valuesInRows ? rLine.valueIndex : cLine.valueIndex;
  const valueField = pivot.values[valueIndex] ?? pivot.values[0];
  if (!valueField) return undefined;
  const valueLabel = valueField.customName ?? defaultPivotValueLabel(valueField.fieldName, valueField.aggregation);
  const rowFieldName = (rLine.path.length > 0 ? rLine.path[rLine.path.length - 1]!.fieldName : undefined)
    ?? pivot.rows[0]?.fieldName;
  const colFieldName = (cLine.path.length > 0 ? cLine.path[cLine.path.length - 1]!.fieldName : undefined)
    ?? pivot.columns[0]?.fieldName;
  const colScope = (cLine.kind === 'item' || cLine.kind === 'subtotal')
    ? cLine.path.map(n => ({ fieldName: n.fieldName, itemLabel: n.item.label }))
    : [];
  const rowScope = (rLine.kind === 'item' || rLine.kind === 'subtotal')
    ? rLine.path.map(n => ({ fieldName: n.fieldName, itemLabel: n.item.label }))
    : [];
  const colScopeLabel = colScope.length > 0 ? cLine.path.map(n => n.item.displayLabel).join(' - ') : 'Grand Total';
  const rowScopeLabel = rowScope.length > 0 ? rLine.path.map(n => n.item.displayLabel).join(' - ') : 'Grand Total';
  return {
    rowFieldName,
    colFieldName,
    colScope,
    rowScope,
    colScopeLabel,
    rowScopeLabel,
    valueField,
    valueLabel,
    canSortTopToBottom: Boolean(rowFieldName),
    canSortLeftToRight: Boolean(colFieldName),
  };
}

export function collectFieldCollapsibleKeys(
  document: WorkbookDocument,
  pivot: PivotTableDocument,
  fieldName: string,
): readonly string[] {
  const fieldIndex = pivot.rows.findIndex(rf => rf.fieldName === fieldName);
  if (fieldIndex < 0 || fieldIndex >= pivot.rows.length - 1) return [];
  const { records: allRecords, fieldFormats } = extractPivotRecords(document, pivot.source, pivot.fieldGroups);
  const date1904 = document.dateSystem === '1904';
  const visibleRecords = allRecords.filter(record =>
    pivot.filters.every(filter => {
      if (!filter.hiddenItems?.length) return true;
      const raw = record[filter.fieldName] ?? null;
      const fmt = fieldFormats[filter.fieldName];
      const rawLower = formatPivotItemLabel(raw).toLowerCase();
      const fmtLower = fmt ? formatPivotItemLabel(raw, fmt, date1904).toLowerCase() : rawLower;
      return !filter.hiddenItems.some(h => {
        const lower = h.toLowerCase();
        return lower === rawLower || lower === fmtLower;
      });
    }) &&
    pivot.rows.every(rf => !rf.hiddenItems?.length || !rf.hiddenItems.includes(formatPivotItemLabel(record[rf.fieldName] ?? null))) &&
    pivot.columns.every(cf => !cf.hiddenItems?.length || !cf.hiddenItems.includes(formatPivotItemLabel(record[cf.fieldName] ?? null))),
  );
  const rowTree = buildAxisTree(visibleRecords, pivot.rows, pivot.values, fieldFormats);
  const keys: string[] = [];
  const walk = (nodes: readonly AxisNode[]) => {
    for (const node of nodes) {
      if (node.level === fieldIndex && node.fieldName === fieldName && node.children.length > 0) {
        keys.push(node.key);
      } else if (node.level < fieldIndex) {
        walk(node.children);
      }
    }
  };
  walk(rowTree);
  return keys;
}

export function resolveActivePivotField(
  document: WorkbookDocument,
  pivot: PivotTableDocument,
  target: CellReference,
): ActivePivotFieldInfo | undefined {
  if (target.sheetId !== pivot.target.sheetId) return undefined;
  const rowOffset = target.row - pivot.target.row;
  const colOffset = target.column - pivot.target.column;
  if (rowOffset < 0 || colOffset < 0) return undefined;
  const internal = evaluatePivotInternal(document, pivot);
  if (rowOffset >= internal.evaluation.rows || colOffset >= internal.evaluation.columns) return undefined;

  const cell = internal.evaluation.cells.find(c => c.rowOffset === rowOffset && c.colOffset === colOffset);
  if (cell?.role === 'filter' && cell.fieldName) {
    return {
      displayName: cell.fieldName,
      fieldName: cell.fieldName,
      area: 'filters',
      canExpandCollapse: false,
    };
  }
  if (cell?.valueFieldId) {
    const vf = pivot.values.find(v => v.id === cell.valueFieldId);
    if (vf) {
      return {
        displayName: vf.customName ?? defaultPivotValueLabel(vf.fieldName, vf.aggregation),
        fieldName: vf.fieldName,
        area: 'values',
        valueField: vf,
        canExpandCollapse: false,
      };
    }
  }
  if (cell?.fieldName) {
    const rowIdx = pivot.rows.findIndex(rf => rf.fieldName === cell.fieldName);
    if (rowIdx >= 0 && (cell.role === 'rowLabel' || cell.role === 'subtotal' || (cell.role === 'header' && colOffset < internal.dataStartCol))) {
      const axisField = pivot.rows[rowIdx]!;
      return {
        displayName: axisField.fieldName,
        fieldName: axisField.fieldName,
        area: 'rows',
        axisField,
        canExpandCollapse: rowIdx < pivot.rows.length - 1,
      };
    }
    const colIdx = pivot.columns.findIndex(cf => cf.fieldName === cell.fieldName);
    if (colIdx >= 0) {
      const axisField = pivot.columns[colIdx]!;
      return {
        displayName: axisField.fieldName,
        fieldName: axisField.fieldName,
        area: 'columns',
        axisField,
        canExpandCollapse: false,
      };
    }
  }

  if (colOffset >= internal.dataStartCol && pivot.values.length > 0) {
    const vf = pivot.values[0]!;
    return {
      displayName: vf.customName ?? defaultPivotValueLabel(vf.fieldName, vf.aggregation),
      fieldName: vf.fieldName,
      area: 'values',
      valueField: vf,
      canExpandCollapse: false,
    };
  }
  if (pivot.rows.length > 0) {
    const rowIdx = pivot.reportLayout !== 'compact' && colOffset < pivot.rows.length ? colOffset : 0;
    const axisField = pivot.rows[rowIdx]!;
    return {
      displayName: axisField.fieldName,
      fieldName: axisField.fieldName,
      area: 'rows',
      axisField,
      canExpandCollapse: rowIdx < pivot.rows.length - 1,
    };
  }
  if (pivot.columns.length > 0) {
    const axisField = pivot.columns[0]!;
    return {
      displayName: axisField.fieldName,
      fieldName: axisField.fieldName,
      area: 'columns',
      axisField,
      canExpandCollapse: false,
    };
  }
  if (pivot.filters.length > 0) {
    const filterField = pivot.filters[0]!;
    return {
      displayName: filterField.fieldName,
      fieldName: filterField.fieldName,
      area: 'filters',
      canExpandCollapse: false,
    };
  }
  if (pivot.values.length > 0) {
    const vf = pivot.values[0]!;
    return {
      displayName: vf.customName ?? defaultPivotValueLabel(vf.fieldName, vf.aggregation),
      fieldName: vf.fieldName,
      area: 'values',
      valueField: vf,
      canExpandCollapse: false,
    };
  }
  return undefined;
}

export function findPivotContainingCell(
  document: WorkbookDocument,
  target: CellReference,
): PivotTableDocument | undefined {
  for (const pivot of document.pivots ?? []) {
    if (pivot.target.sheetId !== target.sheetId) continue;
    const extent = pivot.extent;
    if (extent) {
      if (target.row >= extent.row && target.row < extent.row + extent.rows &&
          target.column >= extent.column && target.column < extent.column + extent.columns) {
        return pivot;
      }
    } else if (target.row === pivot.target.row && target.column === pivot.target.column) {
      return pivot;
    }
  }
  return undefined;
}

function matchesAxisItem(node: AxisNode, query: PivotScalar): boolean {
  if (typeof query === 'object' && query !== null) return false;
  if (typeof query === 'string') return query.toLowerCase() === node.item.label.toLowerCase();
  if (typeof query === 'number') {
    return (typeof node.item.raw === 'number' && node.item.raw === query) || String(query) === node.item.label;
  }
  if (typeof query === 'boolean') {
    return (typeof node.item.raw === 'boolean' && node.item.raw === query) ||
      (query ? 'TRUE' : 'FALSE') === node.item.label.toUpperCase();
  }
  return node.item.raw === null || node.item.label === '';
}

function matchesAxisLine(
  line: AxisLine,
  queries: ReadonlyMap<string, PivotScalar>,
  axisLength: number,
): boolean {
  if (queries.size === 0) {
    return axisLength === 0 ? line.path.length === 0 : line.kind === 'grandTotal';
  }
  if (line.kind === 'item' && line.hasChildren && !line.collapsed) return false;
  if (line.path.length !== queries.size) return false;
  return line.path.every(node => {
    const fieldKey = node.fieldName.toLowerCase();
    return queries.has(fieldKey) && matchesAxisItem(node, queries.get(fieldKey)!);
  });
}

export function queryPivotData(
  document: WorkbookDocument,
  pivot: PivotTableDocument,
  dataField: string,
  pairs: readonly (readonly [string, PivotScalar])[],
  cache?: PivotEvaluationCache,
): PivotScalar {
  const refErr: Extract<CellCache, { kind: 'error' }> = { kind: 'error', value: '#REF!' };
  if (pivot.values.length === 0) return refErr;

  const targetName = dataField.trim().toLowerCase();
  if (!targetName) return refErr;
  const valueIdx = pivot.values.findIndex(v =>
    v.customName?.trim().toLowerCase() === targetName ||
    defaultPivotValueLabel(v.fieldName, v.aggregation).toLowerCase() === targetName ||
    v.fieldName.toLowerCase() === targetName,
  );
  if (valueIdx < 0) return refErr;

  const rowFieldKeys = new Set(pivot.rows.map(rf => rf.fieldName.toLowerCase()));
  const colFieldKeys = new Set(pivot.columns.map(cf => cf.fieldName.toLowerCase()));
  const seenFields = new Set<string>();
  const rowQueries = new Map<string, PivotScalar>();
  const colQueries = new Map<string, PivotScalar>();

  for (const [rawField, rawItem] of pairs) {
    if (typeof rawItem === 'object' && rawItem !== null) return rawItem;
    const key = rawField.trim().toLowerCase();
    if (!key || seenFields.has(key)) return refErr;
    seenFields.add(key);
    if (rowFieldKeys.has(key)) rowQueries.set(key, rawItem);
    else if (colFieldKeys.has(key)) colQueries.set(key, rawItem);
    else return refErr;
  }

  let internal = cache?.get(pivot.id);
  if (!internal) {
    internal = evaluatePivotInternal(document, pivot);
    cache?.set(pivot.id, internal);
  }

  const rIdx = internal.rowLines.findIndex(line =>
    (!internal!.hasMultipleValues || !internal!.valuesInRows || line.valueIndex === valueIdx) &&
    matchesAxisLine(line, rowQueries, pivot.rows.length),
  );
  if (rIdx < 0) return refErr;

  const cIdx = internal.colLines.findIndex(line =>
    (!internal!.hasMultipleValues || internal!.valuesInRows || line.valueIndex === valueIdx) &&
    matchesAxisLine(line, colQueries, pivot.columns.length),
  );
  if (cIdx < 0) return refErr;

  const cellVal = internal.displayMatrix[rIdx]?.[cIdx];
  if (!cellVal || cellVal.kind === 'blank') return 0;
  if (cellVal.kind === 'error') return cellVal;
  return cellVal.value;
}

export function detectPivotDateFields(
  document: WorkbookDocument,
  pivot: PivotTableDocument,
): readonly string[] {
  const { fields, records, fieldFormats } = extractPivotRecords(document, pivot.source);
  if (records.length === 0) return [];
  const dateFields: string[] = [];
  for (const field of fields) {
    const fmt = fieldFormats[field];
    let hasDate = false;
    let valid = true;
    for (const record of records) {
      const value = record[field];
      if (value === null || value === undefined || value === '') continue;
      const parsed = parsePivotDateValue(value, fmt);
      if (!parsed) {
        valid = false;
        break;
      }
      hasDate = true;
    }
    if (hasDate && valid) {
      dateFields.push(field);
    }
  }
  return dateFields;
}

export interface TimelineDateBounds {
  readonly minDate: string;
  readonly maxDate: string;
  readonly populatedDates: ReadonlySet<string>;
}

export function extractTimelineDateBounds(
  document: WorkbookDocument,
  pivotIds: readonly DocumentId[],
  fieldName: string,
): TimelineDateBounds | undefined {
  const pivots = (document.pivots ?? []).filter(p => pivotIds.includes(p.id));
  const populatedDates = new Set<string>();
  let minDate: string | undefined;
  let maxDate: string | undefined;

  for (const pivot of pivots) {
    const { records, fieldFormats } = extractPivotRecords(document, pivot.source);
    const fmt = fieldFormats[fieldName];
    for (const record of records) {
      const parsed = parsePivotDateValue(record[fieldName] ?? null, fmt);
      if (!parsed) continue;
      populatedDates.add(parsed);
      if (minDate === undefined || parsed < minDate) minDate = parsed;
      if (maxDate === undefined || parsed > maxDate) maxDate = parsed;
    }
  }

  if (minDate === undefined || maxDate === undefined) return undefined;
  return { minDate, maxDate, populatedDates };
}
