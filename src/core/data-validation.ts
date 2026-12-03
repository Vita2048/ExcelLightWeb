import type { AxisEdit } from './axis-edit';
import { remapExtentsForRemovedRows, remapExtentsForSort, shiftExtentWithClamp, subtractExtents } from './conditional-format';
import {
  rewriteSheetReferences, sameSheet, shiftReferences,
} from './formula-references';
import type { CellExtent, Coordinate, DocumentId, IdFactory, SheetDocument } from './workbook';

export const dataValidationLimits = Object.freeze({
  rulesPerSheet: 2000,
  areasPerRule: 1000,
  maxTitleLength: 255,
  maxMessageLength: 1024,
});

export const dataValidationTypes = Object.freeze([
  'any',
  'whole',
  'decimal',
  'list',
  'date',
  'time',
  'textLength',
  'custom',
] as const);
export type DataValidationType = typeof dataValidationTypes[number];

export const dataValidationOperators = Object.freeze([
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
] as const);
export type DataValidationOperator = typeof dataValidationOperators[number];

export const dataValidationErrorStyles = Object.freeze([
  'stop',
  'warning',
  'information',
] as const);
export type DataValidationErrorStyle = typeof dataValidationErrorStyles[number];

export const dataValidationImeModes = Object.freeze([
  'noControl',
  'off',
  'on',
  'disabled',
  'hiragana',
  'fullKatakana',
  'halfKatakana',
  'fullAlpha',
  'halfAlpha',
  'fullHangul',
  'halfHangul',
] as const);
export type DataValidationImeMode = typeof dataValidationImeModes[number];

export interface DataValidationRule {
  readonly id: DocumentId;
  readonly sqref: readonly CellExtent[];
  readonly type: DataValidationType;
  readonly operator?: DataValidationOperator;
  readonly formula1?: string;
  readonly formula2?: string;
  readonly allowBlank?: boolean;
  /** Intuitive UI semantics: `true` (or omitted on `'list'`) shows dropdown; `false` hides it. */
  readonly showDropDown?: boolean;
  readonly showInputMessage?: boolean;
  readonly inputTitle?: string;
  readonly inputMessage?: string;
  readonly showErrorMessage?: boolean;
  readonly errorStyle?: DataValidationErrorStyle;
  readonly errorTitle?: string;
  readonly errorMessage?: string;
  readonly imeMode?: DataValidationImeMode;
}

export function ruleRequiresOperator(type: DataValidationType): boolean {
  return type === 'whole' || type === 'decimal' || type === 'date' || type === 'time' || type === 'textLength';
}

export function operatorRequiresSecondFormula(operator: DataValidationOperator | undefined): boolean {
  const effective = operator ?? 'between';
  return effective === 'between' || effective === 'notBetween';
}

/** Returns a sheet snapshot with `dataValidations` updated (omitted when empty). */
export function withDataValidations(
  sheet: SheetDocument,
  rules: readonly DataValidationRule[] | undefined,
): SheetDocument {
  if (rules === sheet.dataValidations) return sheet;
  const { dataValidations: _prev, ...rest } = sheet;
  return rules && rules.length > 0 ? { ...rest, dataValidations: rules } : rest;
}

function pointInExtent(area: CellExtent, point: Coordinate): boolean {
  return point.row >= area.row && point.row < area.row + area.rows &&
    point.column >= area.column && point.column < area.column + area.columns;
}

/** Finds the data validation rule covering `point` inside `rules`, if any. */
export function findDataValidationInRules(
  rules: readonly DataValidationRule[] | undefined,
  point: Coordinate,
): DataValidationRule | undefined {
  if (!rules || rules.length === 0) return undefined;
  for (let i = rules.length - 1; i >= 0; i--) {
    const rule = rules[i]!;
    if (rule.sqref.some(area => pointInExtent(area, point))) return rule;
  }
  return undefined;
}

/** Finds the data validation rule covering `point` on `sheet`, if any. */
export function findDataValidationAt(sheet: SheetDocument, point: Coordinate): DataValidationRule | undefined {
  return findDataValidationInRules(sheet.dataValidations, point);
}

/** Compares two rules for identical validation settings (ignoring `id` and `sqref`). */
export function dataValidationSettingsEqual(a: DataValidationRule, b: DataValidationRule): boolean {
  return a.type === b.type &&
    (a.operator ?? (ruleRequiresOperator(a.type) ? 'between' : undefined)) ===
      (b.operator ?? (ruleRequiresOperator(b.type) ? 'between' : undefined)) &&
    (a.formula1 ?? undefined) === (b.formula1 ?? undefined) &&
    (a.formula2 ?? undefined) === (b.formula2 ?? undefined) &&
    (a.allowBlank ?? true) === (b.allowBlank ?? true) &&
    (a.showDropDown ?? (a.type === 'list')) === (b.showDropDown ?? (b.type === 'list')) &&
    (a.showInputMessage ?? false) === (b.showInputMessage ?? false) &&
    (a.inputTitle ?? '') === (b.inputTitle ?? '') &&
    (a.inputMessage ?? '') === (b.inputMessage ?? '') &&
    (a.showErrorMessage ?? true) === (b.showErrorMessage ?? true) &&
    (a.errorStyle ?? 'stop') === (b.errorStyle ?? 'stop') &&
    (a.errorTitle ?? '') === (b.errorTitle ?? '') &&
    (a.errorMessage ?? '') === (b.errorMessage ?? '') &&
    (a.imeMode ?? 'noControl') === (b.imeMode ?? 'noControl');
}

/** Subtracts `extents` from every rule's `sqref`, dropping rules left with no areas. */
export function clearDataValidationsInExtents(
  rules: readonly DataValidationRule[] | undefined,
  extents: readonly CellExtent[],
): readonly DataValidationRule[] {
  if (!rules || rules.length === 0 || extents.length === 0) return rules ?? [];
  let changed = false;
  const next: DataValidationRule[] = [];
  for (const rule of rules) {
    const remaining = subtractExtents(rule.sqref, extents);
    const ruleChanged = remaining.length !== rule.sqref.length || remaining.some((area, idx) => area !== rule.sqref[idx]);
    if (ruleChanged) changed = true;
    if (remaining.length > 0) {
      next.push(ruleChanged ? { ...rule, sqref: remaining } : rule);
    }
  }
  return changed ? next : rules;
}

function safeRewriteFormula(source: string, rewrite: (source: string) => string): string {
  try {
    return rewrite(source);
  } catch {
    return source;
  }
}

/** Rewrites formula references in a validation formula1/formula2 while leaving inline literals untouched. */
export function rewriteDataValidationFormula(
  formula: string | undefined,
  rewrite: (source: string) => string,
  isList: boolean,
): string | undefined {
  if (formula === undefined) return undefined;
  const trimmed = formula.trim();
  if (trimmed === '') return formula;
  if (isList && !trimmed.startsWith('=')) return formula;
  const prefixed = trimmed.startsWith('=') ? trimmed : '=' + trimmed;
  const rewritten = safeRewriteFormula(prefixed, rewrite);
  if (rewritten === prefixed) return formula;
  return trimmed.startsWith('=') ? rewritten : (rewritten.startsWith('=') ? rewritten.slice(1) : rewritten);
}

/** Rewrites `formula1` and `formula2` inside a single `DataValidationRule`. */
export function rewriteDataValidationRuleFormulas(
  rule: DataValidationRule,
  rewrite: (source: string) => string,
): DataValidationRule {
  const isList = rule.type === 'list';
  const f1 = rewriteDataValidationFormula(rule.formula1, rewrite, isList);
  const f2 = rewriteDataValidationFormula(rule.formula2, rewrite, false);
  if (f1 === rule.formula1 && f2 === rule.formula2) return rule;
  return {
    ...rule,
    ...(f1 !== undefined ? { formula1: f1 } : {}),
    ...(f2 !== undefined ? { formula2: f2 } : {}),
  };
}

/** Rewrites cross-sheet references in validation rules on sheet delete or rename. */
export function rewriteDataValidationsForSheetChange(
  rules: readonly DataValidationRule[] | undefined,
  targetName: string,
  newName?: string,
  originalOrder?: readonly string[],
): readonly DataValidationRule[] | undefined {
  if (!rules || rules.length === 0) return rules;
  let changed = false;
  const next = rules.map(rule => {
    const rewritten = rewriteDataValidationRuleFormulas(
      rule,
      source => rewriteSheetReferences(source, targetName, newName, originalOrder),
    );
    if (rewritten !== rule) changed = true;
    return rewritten;
  });
  return changed ? next : rules;
}

/** Clones validation rules for a duplicated sheet with fresh rule IDs and rewritten self-sheet refs. */
export function cloneDataValidationsForSheetCopy(
  rules: readonly DataValidationRule[] | undefined,
  sourceName: string,
  copyName: string,
  makeId: IdFactory,
): readonly DataValidationRule[] | undefined {
  if (!rules || rules.length === 0) return undefined;
  return rules.map(rule => {
    const rewritten = rewriteDataValidationRuleFormulas(
      rule,
      source => rewriteSheetReferences(source, sourceName, copyName),
    );
    return { ...rewritten, id: makeId() };
  });
}

/** Shifts rule `sqref` boxes (on the edited sheet) and formula references across row/column edits. */
export function rewriteDataValidationsForAxisEdit(
  rules: readonly DataValidationRule[] | undefined,
  edit: AxisEdit,
  targetSheetName: string,
  currentSheetName: string,
  sheetOrder?: readonly string[],
): readonly DataValidationRule[] | undefined {
  if (!rules || rules.length === 0) return rules;
  const isSameSheet = sameSheet(targetSheetName, currentSheetName);
  let changed = false;
  const nextRules: DataValidationRule[] = [];
  for (const rule of rules) {
    let sqref = rule.sqref;
    if (isSameSheet) {
      const shiftedAreas = rule.sqref.flatMap(area => shiftExtentWithClamp(edit, area));
      if (shiftedAreas.length === 0) {
        changed = true;
        continue;
      }
      if (shiftedAreas.length !== rule.sqref.length ||
          shiftedAreas.some((area, idx) => {
            const prev = rule.sqref[idx]!;
            return area.row !== prev.row || area.column !== prev.column || area.rows !== prev.rows || area.columns !== prev.columns;
          })) {
        sqref = shiftedAreas.slice(0, dataValidationLimits.areasPerRule);
        changed = true;
      }
    }
    const rewritten = rewriteDataValidationRuleFormulas(
      rule,
      source => shiftReferences(source, currentSheetName, targetSheetName, edit, sheetOrder),
    );
    if (rewritten !== rule) changed = true;
    nextRules.push(sqref === rule.sqref ? rewritten : { ...rewritten, sqref });
  }
  return changed ? nextRules : rules;
}

/** Remaps rule `sqref` extents when rows inside a sorted block move. */
export function remapDataValidationsForSort(
  rules: readonly DataValidationRule[] | undefined,
  firstRow: number,
  lastRow: number,
  firstCol: number,
  lastCol: number,
  ordered: readonly number[],
  rows: readonly number[],
): readonly DataValidationRule[] | undefined {
  if (!rules?.length) return rules;
  const rowMap = new Map<number, number>();
  let anyMoved = false;
  for (let i = 0; i < rows.length; i++) {
    rowMap.set(ordered[i]!, rows[i]!);
    if (ordered[i] !== rows[i]) anyMoved = true;
  }
  if (!anyMoved) return rules;

  let changed = false;
  const nextRules = rules.map(rule => {
    const nextAreas = remapExtentsForSort(
      rule.sqref,
      firstRow,
      lastRow,
      firstCol,
      lastCol,
      rowMap,
      dataValidationLimits.areasPerRule,
    );
    if (!nextAreas) return rule;
    changed = true;
    return { ...rule, sqref: nextAreas };
  });
  return changed ? nextRules : rules;
}

/** Remaps rule `sqref` extents when duplicate rows are removed and kept rows compact upward. */
export function remapDataValidationsForRemovedRows(
  rules: readonly DataValidationRule[] | undefined,
  firstRow: number,
  lastWorkRow: number,
  firstCol: number,
  lastWorkCol: number,
  rowMap: ReadonlyMap<number, number>,
): readonly DataValidationRule[] | undefined {
  if (!rules?.length) return rules;
  let changed = false;
  const nextRules: DataValidationRule[] = [];
  for (const rule of rules) {
    const nextAreas = remapExtentsForRemovedRows(
      rule.sqref,
      firstRow,
      lastWorkRow,
      firstCol,
      lastWorkCol,
      rowMap,
      dataValidationLimits.areasPerRule,
    );
    if (!nextAreas) {
      nextRules.push(rule);
      continue;
    }
    changed = true;
    if (nextAreas.length > 0) nextRules.push({ ...rule, sqref: nextAreas });
  }
  return changed ? nextRules : rules;
}
