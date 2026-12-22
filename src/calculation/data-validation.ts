import {
  findDataValidationInRules,
  type DataValidationErrorStyle,
  type DataValidationOperator,
  type DataValidationRule,
} from '../core/data-validation';
import { formatNumber, formatText } from '../core/formats/cell-format';
import { copyReferences, parseFormula, referenceBox, sameSheet } from '../core/formula-references';
import {
  cellKey,
  findCell,
  resolvedCellStyle,
  type CellCache,
  type CellContent,
  type CellDocument,
  type Coordinate,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';
import { findWorkbookName, resolveStructuredReference } from '../core/workbook-names';
import { ordinalNameKey } from '../core/workbook-validation';
import { parseDateText } from './formula-dates';
import {
  evaluateFormulaValueAt,
  indexNativeInputs,
  type CalculationOptions,
  type NativeInputs,
} from './native-calculator';

export type DataValidationEvalResult =
  | { readonly valid: true }
  | {
    readonly valid: false;
    readonly rule: DataValidationRule;
    readonly errorStyle: DataValidationErrorStyle;
    readonly title: string;
    readonly message: string;
  };

export type ValidationCandidate =
  | { readonly content: CellContent; readonly cache?: CellCache }
  | CellCache
  | { readonly kind: 'blank' };

type ResolvedScalar = CellCache | { readonly kind: 'blank' };
const blankScalar: ResolvedScalar = { kind: 'blank' };

function defaultErrorTitle(style: DataValidationErrorStyle): string {
  switch (style) {
    case 'stop':
      return 'Invalid Value';
    case 'warning':
      return 'Warning';
    case 'information':
      return 'Information';
  }
}

const defaultErrorMessage = 'This value doesn\'t match the data validation restrictions defined for this cell.';

function scalarCacheToString(cache: CellCache): string {
  switch (cache.kind) {
    case 'number':
      return String(cache.value);
    case 'boolean':
      return cache.value ? 'TRUE' : 'FALSE';
    case 'text':
    case 'error':
      return cache.value;
  }
}

function resolvedToString(value: ResolvedScalar): string {
  return value.kind === 'blank' ? '' : scalarCacheToString(value);
}

function isBlankResolved(value: ResolvedScalar): boolean {
  return value.kind === 'blank' || (value.kind === 'text' && value.value.length === 0);
}

function translateRuleFormula(rule: DataValidationRule, coord: Coordinate, raw: string): string {
  const trimmed = raw.trim();
  const prefixed = trimmed.startsWith('=') ? trimmed : '=' + trimmed;
  const anchor = rule.sqref[0];
  if (!anchor || (anchor.row === coord.row && anchor.column === coord.column)) return prefixed;
  try {
    return copyReferences(prefixed, coord.row - anchor.row, coord.column - anchor.column);
  } catch {
    return prefixed;
  }
}

function parseTimeText(raw: string): number | undefined {
  const trimmed = raw.trim();
  const match = /^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:\s*(AM|PM))?$/iu.exec(trimmed);
  if (!match) return undefined;
  let hours = Number(match[1]);
  const minutes = Number(match[2]);
  const seconds = match[3] ? Number(match[3]) : 0;
  const fraction = match[4] ? Number(`0.${match[4]}`) : 0;
  const ampm = match[5]?.toUpperCase();
  if (!Number.isInteger(hours) || !Number.isInteger(minutes) || !Number.isInteger(seconds)) return undefined;
  if (minutes < 0 || minutes >= 60 || seconds < 0 || seconds >= 60) return undefined;
  if (ampm) {
    if (hours < 1 || hours > 12) return undefined;
    if (ampm === 'AM' && hours === 12) hours = 0;
    else if (ampm === 'PM' && hours !== 12) hours += 12;
  } else if (hours < 0 || hours >= 24) {
    return undefined;
  }
  return (hours * 3600 + minutes * 60 + seconds + fraction) / 86_400;
}

function parseNumericLiteral(raw: string): number | undefined {
  const trimmed = raw.trim();
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu.test(trimmed)) return undefined;
  const value = Number(trimmed);
  return Number.isFinite(value) ? value : undefined;
}

function parseValidDate(raw: string, locale: string): number | undefined {
  const serial = parseDateText(raw, locale);
  return Number.isFinite(serial) ? serial : undefined;
}

function resolveNumericBound(
  document: WorkbookDocument,
  sheetId: DocumentId,
  coord: Coordinate,
  rule: DataValidationRule,
  rawFormula: string | undefined,
  mode: 'number' | 'date' | 'time',
  options?: CalculationOptions,
  sharedInputs?: NativeInputs,
): number | undefined {
  if (rawFormula === undefined) return undefined;
  const trimmed = rawFormula.trim();
  if (!trimmed) return undefined;
  const locale = options?.locale ?? 'en-US';
  if (!trimmed.startsWith('=')) {
    const literalNum = parseNumericLiteral(trimmed);
    if (literalNum !== undefined) return literalNum;
    if (mode === 'date') {
      const serial = parseValidDate(trimmed, locale);
      if (serial !== undefined) return serial;
    }
    if (mode === 'time') {
      const timeSerial = parseTimeText(trimmed);
      if (timeSerial !== undefined) return timeSerial;
    }
  }
  const source = translateRuleFormula(rule, coord, trimmed);
  const { cache } = evaluateFormulaValueAt(document, { sheetId, ...coord }, source, options, sharedInputs, false);
  if (cache.kind === 'number' && Number.isFinite(cache.value)) return cache.value;
  if (cache.kind === 'text') {
    if (mode === 'date') return parseValidDate(cache.value, locale);
    if (mode === 'time') return parseTimeText(cache.value);
  }
  return undefined;
}

function compareWithOperator(
  value: number,
  operator: DataValidationOperator | undefined,
  bound1: number | undefined,
  bound2: number | undefined,
): boolean {
  if (bound1 === undefined || !Number.isFinite(bound1)) return false;
  const op = operator ?? 'between';
  switch (op) {
    case 'between': {
      if (bound2 === undefined || !Number.isFinite(bound2)) return false;
      const lo = Math.min(bound1, bound2);
      const hi = Math.max(bound1, bound2);
      return value >= lo && value <= hi;
    }
    case 'notBetween': {
      if (bound2 === undefined || !Number.isFinite(bound2)) return false;
      const lo = Math.min(bound1, bound2);
      const hi = Math.max(bound1, bound2);
      return value < lo || value > hi;
    }
    case 'equal':
      return value === bound1;
    case 'notEqual':
      return value !== bound1;
    case 'greaterThan':
      return value > bound1;
    case 'lessThan':
      return value < bound1;
    case 'greaterThanOrEqual':
      return value >= bound1;
    case 'lessThanOrEqual':
      return value <= bound1;
  }
}

interface ListSourceArea {
  readonly sheet: SheetDocument;
  readonly top: number;
  readonly left: number;
  readonly rows: number;
  readonly columns: number;
}

function resolveListSourceArea(
  document: WorkbookDocument,
  sheetId: DocumentId,
  coord: Coordinate,
  source: string,
): ListSourceArea | undefined {
  let parsed: ReturnType<typeof parseFormula>;
  try {
    parsed = parseFormula(source);
  } catch {
    return undefined;
  }
  const expr = parsed.expression;
  if (expr.kind === 'reference') {
    if (expr.reference.endSheet !== undefined) return undefined;
    const sheet = expr.reference.sheet !== undefined
      ? document.sheets.find(s => sameSheet(s.name, expr.reference.sheet!))
      : document.sheets.find(s => s.id === sheetId);
    if (!sheet) return undefined;
    const box = referenceBox(expr.reference);
    return {
      sheet,
      top: box.top,
      left: box.left,
      rows: box.bottom - box.top + 1,
      columns: box.right - box.left + 1,
    };
  }
  if (expr.kind === 'name') {
    const entry = findWorkbookName(document, expr.name, sheetId);
    if (!entry) return undefined;
    if (entry.formula !== undefined) {
      return resolveListSourceArea(document, sheetId, coord, entry.formula);
    }
    if (entry.area.invalid) return undefined;
    const sheet = document.sheets.find(s => s.id === entry.area.sheetId);
    if (!sheet) return undefined;
    return {
      sheet,
      top: entry.area.row,
      left: entry.area.column,
      rows: entry.area.rows,
      columns: entry.area.columns,
    };
  }
  if (expr.kind === 'spill' && expr.target.kind === 'reference' && expr.target.reference.endSheet === undefined) {
    const ref = expr.target.reference;
    const sheet = ref.sheet !== undefined
      ? document.sheets.find(s => sameSheet(s.name, ref.sheet!))
      : document.sheets.find(s => s.id === sheetId);
    if (!sheet) return undefined;
    const box = referenceBox(ref);
    if (box.top !== box.bottom || box.left !== box.right) return undefined;
    const anchor = findCell(sheet, { row: box.top, column: box.left });
    const ext = anchor?.spillExtent;
    return {
      sheet,
      top: box.top,
      left: box.left,
      rows: ext?.rows ?? 1,
      columns: ext?.columns ?? 1,
    };
  }
  if (expr.kind === 'structured') {
    const area = resolveStructuredReference(document, expr.reference, { sheetId, ...coord });
    if (!area || area.invalid) return undefined;
    const sheet = document.sheets.find(s => s.id === area.sheetId);
    if (!sheet) return undefined;
    return {
      sheet,
      top: area.row,
      left: area.column,
      rows: area.rows,
      columns: area.columns,
    };
  }
  return undefined;
}

function formatSourceScalar(
  entry: CellCache,
  sheet: SheetDocument | undefined,
  row: number,
  column: number,
  locale?: string,
): string {
  if (sheet) {
    const cell = findCell(sheet, { row, column });
    const fmt = resolvedCellStyle(sheet, { row, column }, cell)?.numberFormat;
    if (fmt) {
      if (entry.kind === 'number') return formatNumber(entry.value, fmt, locale).text;
      if (entry.kind === 'text') return formatText(entry.value, fmt).text;
    }
  }
  return scalarCacheToString(entry);
}

export interface ValidationListEntry {
  /** Text shown in the dropdown (source cell number format applied). */
  readonly display: string;
  /** Underlying value stored in the cell when the entry is picked. */
  readonly raw: string;
}
export function resolveValidationListEntries(
  document: WorkbookDocument,
  sheetId: DocumentId,
  coord: Coordinate,
  rule: DataValidationRule,
  options?: CalculationOptions,
  sharedInputs?: NativeInputs,
): readonly ValidationListEntry[] {
  if (rule.type !== 'list' || !rule.formula1) return [];
  const trimmed = rule.formula1.trim();
  if (!trimmed) return [];
  if (!trimmed.startsWith('=')) {
    const unquoted = trimmed.startsWith('"') && trimmed.endsWith('"') && trimmed.length >= 2
      ? trimmed.slice(1, -1)
      : trimmed;
    if (unquoted.length === 0) return [];
    return unquoted.split(',').map(item => ({ display: item, raw: item }));
  }
  const source = translateRuleFormula(rule, coord, trimmed);
  const res = evaluateFormulaValueAt(document, { sheetId, ...coord }, source, options, sharedInputs, true);
  const srcArea = resolveListSourceArea(document, sheetId, coord, source);
  if (res.spill) {
    const entries: ValidationListEntry[] = [];
    const canMapCoords = srcArea !== undefined && res.spill.columns === srcArea.columns && res.spill.rows <= srcArea.rows;
    res.spill.cells.forEach((entry, index) => {
      if (entry === null) {
        if (rule.allowBlank === false) entries.push({ display: '', raw: '' });
        return;
      }
      if (entry.kind === 'error') return;
      const raw = scalarCacheToString(entry);
      const display = canMapCoords
        ? formatSourceScalar(
            entry,
            srcArea.sheet,
            srcArea.top + Math.floor(index / res.spill!.columns),
            srcArea.left + (index % res.spill!.columns),
            options?.locale,
          )
        : raw;
      if (display === '' && rule.allowBlank !== false) return;
      entries.push({ display, raw });
    });
    return entries;
  }
  if (res.cache.kind === 'error') return [];
  const raw = scalarCacheToString(res.cache);
  const display = srcArea
    ? formatSourceScalar(res.cache, srcArea.sheet, srcArea.top, srcArea.left, options?.locale)
    : raw;
  if (display === '' && rule.allowBlank !== false) return [];
  return [{ display, raw }];
}

/** Resolves dropdown list items for a `'list'` validation rule at `coord`. */
export function resolveValidationListItems(
  document: WorkbookDocument,
  sheetId: DocumentId,
  coord: Coordinate,
  rule: DataValidationRule,
  options?: CalculationOptions,
  sharedInputs?: NativeInputs,
): readonly string[] {
  return resolveValidationListEntries(document, sheetId, coord, rule, options, sharedInputs).map(entry => entry.display);
}

function resolveCandidate(
  document: WorkbookDocument,
  sheetId: DocumentId,
  coord: Coordinate,
  candidate: ValidationCandidate | undefined,
  options?: CalculationOptions,
  sharedInputs?: NativeInputs,
): { readonly scalar: ResolvedScalar; readonly content: CellContent; readonly cache?: CellCache } {
  if (!candidate) return { scalar: blankScalar, content: { kind: 'blank' } };
  if ('content' in candidate) {
    const content = candidate.content;
    if (content.kind === 'blank') {
      return { scalar: candidate.cache ?? blankScalar, content, ...(candidate.cache ? { cache: candidate.cache } : {}) };
    }
    if (content.kind === 'number' || content.kind === 'text' || content.kind === 'boolean') {
      return { scalar: content, content, cache: content };
    }
    if (content.kind === 'python') {
      const val = candidate.cache ?? (content.block?.hasResult && content.block.lastValue ? content.block.lastValue : undefined);
      return { scalar: val ?? blankScalar, content, ...(val ? { cache: val } : {}) };
    }
    const evaluated = candidate.cache ?? evaluateFormulaValueAt(document, { sheetId, ...coord }, content.source, options, sharedInputs, false).cache;
    return { scalar: evaluated, content, cache: evaluated };
  }
  if (candidate.kind === 'blank') {
    return { scalar: blankScalar, content: { kind: 'blank' } };
  }
  if (candidate.kind === 'error') {
    return { scalar: candidate, content: { kind: 'blank' }, cache: candidate };
  }
  return { scalar: candidate, content: candidate, cache: candidate };
}

function withCandidateCell(
  document: WorkbookDocument,
  sheetId: DocumentId,
  coord: Coordinate,
  content: CellContent,
  cache: CellCache | undefined,
): WorkbookDocument {
  return {
    ...document,
    sheets: document.sheets.map(sheet => {
      if (sheet.id !== sheetId) return sheet;
      const key = cellKey(coord);
      let replaced = false;
      const cells: CellDocument[] = [];
      for (const cell of sheet.cells) {
        if (cellKey(cell) === key) {
          replaced = true;
          if (content.kind !== 'blank' || cell.style !== undefined || cache !== undefined) {
            cells.push({
              ...cell,
              content,
              ...(cache ? { cache } : {}),
            });
          }
        } else {
          cells.push(cell);
        }
      }
      if (!replaced && (content.kind !== 'blank' || cache !== undefined)) {
        cells.push({
          id: '__dv_candidate__',
          row: coord.row,
          column: coord.column,
          content,
          ...(cache ? { cache } : {}),
        });
      }
      return { ...sheet, cells };
    }),
  };
}

/** Evaluates whether `candidate` satisfies `rule` at `(sheetId, coord)`. */
export function evaluateDataValidationCell(
  document: WorkbookDocument,
  sheetId: DocumentId,
  coord: Coordinate,
  candidate: ValidationCandidate | undefined,
  rule: DataValidationRule,
  options?: CalculationOptions,
  sharedInputs?: NativeInputs,
): DataValidationEvalResult {
  const errorStyle = rule.errorStyle ?? 'stop';
  const fail = (): DataValidationEvalResult => ({
    valid: false,
    rule,
    errorStyle,
    title: rule.errorTitle?.trim() || defaultErrorTitle(errorStyle),
    message: rule.errorMessage?.trim() || defaultErrorMessage,
  });

  if (rule.type === 'any') return { valid: true };

  const resolved = resolveCandidate(document, sheetId, coord, candidate, options, sharedInputs);
  const allowBlank = rule.allowBlank !== false;
  const blank = isBlankResolved(resolved.scalar);
  if (blank && allowBlank) return { valid: true };

  if (rule.type === 'custom') {
    if (!rule.formula1?.trim()) return { valid: true };
    const source = translateRuleFormula(rule, coord, rule.formula1);
    const virtualDoc = withCandidateCell(document, sheetId, coord, resolved.content, resolved.cache);
    const { cache } = evaluateFormulaValueAt(virtualDoc, { sheetId, ...coord }, source, options, undefined, false);
    if (cache.kind === 'boolean') return cache.value ? { valid: true } : fail();
    if (cache.kind === 'number') return Number.isFinite(cache.value) && cache.value !== 0 ? { valid: true } : fail();
    return fail();
  }

  if (blank) return fail();
  if (resolved.scalar.kind === 'error') return fail();

  switch (rule.type) {
    case 'list': {
      const entries = resolveValidationListEntries(document, sheetId, coord, rule, options, sharedInputs);
      const needle = resolvedToString(resolved.scalar).toLowerCase();
      return entries.some(entry => entry.display.toLowerCase() === needle || entry.raw.toLowerCase() === needle)
        ? { valid: true }
        : fail();
    }
    case 'whole':
    case 'decimal': {
      if (resolved.scalar.kind !== 'number' || !Number.isFinite(resolved.scalar.value)) return fail();
      if (rule.type === 'whole' && !Number.isInteger(resolved.scalar.value)) return fail();
      const bound1 = resolveNumericBound(document, sheetId, coord, rule, rule.formula1, 'number', options, sharedInputs);
      const bound2 = resolveNumericBound(document, sheetId, coord, rule, rule.formula2, 'number', options, sharedInputs);
      return compareWithOperator(resolved.scalar.value, rule.operator, bound1, bound2) ? { valid: true } : fail();
    }
    case 'date': {
      let serial: number | undefined;
      if (resolved.scalar.kind === 'number' && Number.isFinite(resolved.scalar.value)) {
        serial = resolved.scalar.value;
      } else if (resolved.scalar.kind === 'text') {
        serial = parseValidDate(resolved.scalar.value, options?.locale ?? 'en-US');
      }
      if (serial === undefined) return fail();
      const bound1 = resolveNumericBound(document, sheetId, coord, rule, rule.formula1, 'date', options, sharedInputs);
      const bound2 = resolveNumericBound(document, sheetId, coord, rule, rule.formula2, 'date', options, sharedInputs);
      return compareWithOperator(serial, rule.operator, bound1, bound2) ? { valid: true } : fail();
    }
    case 'time': {
      let serial: number | undefined;
      if (resolved.scalar.kind === 'number' && Number.isFinite(resolved.scalar.value)) {
        serial = resolved.scalar.value;
      } else if (resolved.scalar.kind === 'text') {
        serial = parseTimeText(resolved.scalar.value);
      }
      if (serial === undefined) return fail();
      const bound1 = resolveNumericBound(document, sheetId, coord, rule, rule.formula1, 'time', options, sharedInputs);
      const bound2 = resolveNumericBound(document, sheetId, coord, rule, rule.formula2, 'time', options, sharedInputs);
      return compareWithOperator(serial, rule.operator, bound1, bound2) ? { valid: true } : fail();
    }
    case 'textLength': {
      const length = resolvedToString(resolved.scalar).length;
      const bound1 = resolveNumericBound(document, sheetId, coord, rule, rule.formula1, 'number', options, sharedInputs);
      const bound2 = resolveNumericBound(document, sheetId, coord, rule, rule.formula2, 'number', options, sharedInputs);
      return compareWithOperator(length, rule.operator, bound1, bound2) ? { valid: true } : fail();
    }
  }
}

const maxInvalidCircles = 255;

/** Returns `cellKey` values of populated (and strict-non-blank) cells on `sheetId` that fail their active validation rule, capped at 255. */
export function evaluateSheetInvalidValidationCells(
  document: WorkbookDocument,
  sheetId: DocumentId,
  options?: CalculationOptions,
): ReadonlySet<number> {
  const sheet = document.sheets.find(s => s.id === sheetId);
  const invalid = new Set<number>();
  if (!sheet?.dataValidations?.length) return invalid;
  const sharedInputs = indexNativeInputs(document);
  const evaluatedKeys = new Set<number>();

  for (const cell of sheet.cells) {
    const rule = findDataValidationInRules(sheet.dataValidations, cell);
    if (!rule) continue;
    const isSpillResult = (cell.spillKind === 'formula' || cell.spillKind === 'pivot') && cell.cache;
    if (cell.content.kind === 'blank' && !isSpillResult && rule.allowBlank !== false) {
      continue;
    }
    const key = cellKey(cell);
    evaluatedKeys.add(key);
    const candidate: ValidationCandidate = {
      content: cell.content,
      ...(cell.cache ? { cache: cell.cache } : {}),
    };
    const res = evaluateDataValidationCell(document, sheetId, cell, candidate, rule, options, sharedInputs);
    if (!res.valid) {
      invalid.add(key);
      if (invalid.size >= maxInvalidCircles) return invalid;
    }
  }

  for (const rule of sheet.dataValidations) {
    if (rule.type === 'any' || rule.allowBlank !== false) continue;
    for (const area of rule.sqref) {
      const endRow = area.row + area.rows - 1;
      const endCol = area.column + area.columns - 1;
      for (let r = area.row; r <= endRow; r++) {
        for (let c = area.column; c <= endCol; c++) {
          if (invalid.size >= maxInvalidCircles) return invalid;
          const key = cellKey({ row: r, column: c });
          if (evaluatedKeys.has(key)) continue;
          evaluatedKeys.add(key);
          const coord = { row: r, column: c };
          if (findDataValidationInRules(sheet.dataValidations, coord) !== rule) continue;
          if (rule.type === 'custom') {
            const res = evaluateDataValidationCell(document, sheetId, coord, { kind: 'blank' }, rule, options, sharedInputs);
            if (!res.valid) invalid.add(key);
          } else {
            invalid.add(key);
          }
          if (invalid.size >= maxInvalidCircles) return invalid;
        }
      }
    }
  }

  return invalid;
}
