import {
  evaluateDataValidationCell,
  type DataValidationEvalResult,
} from '../calculation/data-validation';
import {
  clearDataValidationsInExtents,
  dataValidationLimits,
  dataValidationSettingsEqual,
  findDataValidationAt,
  withDataValidations,
  type DataValidationErrorStyle,
  type DataValidationRule,
} from '../core/data-validation';
import {
  assertSheetUnlockedForEdit,
} from '../core/protection';
import {
  findCell,
  resolvedCellStyle,
  type CellExtent,
  type CellReference,
  type CellStyle,
  type Coordinate,
  type DocumentId,
  type IdFactory,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';
import { inferFormulaNumberFormat } from '../core/formats/formula-auto-format';
import { normalizeCellTextRuns, type CellTextRun } from '../core/rich-text';
import { requireDocument, validateExtent } from '../core/workbook-validation';
import { inferEntryNumberFormat, isQuotePrefixedEntry, parseEntry } from './editing-commands';
import { unlockedRangesForSheet, type WorkbookSnapshot } from './workbook-protocol';
import type { SetCellsCommand, StructureCommand } from './workbook-session';

export type DataValidationRuleInput = Omit<DataValidationRule, 'id' | 'sqref'>;
export type DataValidationRulePatch = Partial<Omit<DataValidationRule, 'id'>>;

export type PendingValidationOutcome =
  | { readonly allowed: true }
  | {
    readonly allowed: false;
    readonly rule: DataValidationRule;
    readonly errorStyle: DataValidationErrorStyle;
    readonly title: string;
    readonly message: string;
  };

export type CommitValidatedEditResult =
  | { readonly ok: true; readonly command: SetCellsCommand }
  | { readonly ok: false; readonly violation: Extract<PendingValidationOutcome, { readonly allowed: false }> };

function sheetById(document: WorkbookDocument, sheetId: DocumentId): SheetDocument {
  const sheet = document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  return sheet;
}

function replaceSheetDataValidations(
  document: WorkbookDocument,
  sheetId: DocumentId,
  rules: readonly DataValidationRule[],
): WorkbookDocument {
  return {
    ...document,
    sheets: document.sheets.map(sheet => (sheet.id === sheetId ? withDataValidations(sheet, rules) : sheet)),
  };
}

function hasRuleEffect(rule: DataValidationRuleInput): boolean {
  if (rule.type !== 'any') return true;
  return Boolean(rule.inputTitle?.trim() || rule.inputMessage?.trim());
}

/** Assigns a data validation rule to `areas` (replacing overlapping portions of existing rules). */
export function setDataValidation(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  areas: readonly CellExtent[],
  input: DataValidationRuleInput,
  makeId: IdFactory,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  requireDocument(areas.length >= 1 && areas.length <= dataValidationLimits.areasPerRule,
    `Data validation requires between 1 and ${dataValidationLimits.areasPerRule} range areas.`);
  for (const area of areas) {
    validateExtent(area);
    assertSheetUnlockedForEdit(sheet, area, unlockedRangesForSheet(basis, sheet.id));
  }
  const base = clearDataValidationsInExtents(sheet.dataValidations, areas);
  const next = hasRuleEffect(input)
    ? [...base, { ...input, id: makeId(), sqref: [...areas] } satisfies DataValidationRule]
    : [...base];
  requireDocument(next.length <= dataValidationLimits.rulesPerSheet,
    `A worksheet may contain at most ${dataValidationLimits.rulesPerSheet} data validation rules.`);
  return {
    kind: 'structure',
    label: 'Set data validation',
    document: replaceSheetDataValidations(basis.document, sheetId, next),
  };
}

/** Updates a data validation rule (and optionally all other rules on the sheet with matching settings). */
export function updateDataValidationRule(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  ruleId: DocumentId,
  patch: DataValidationRulePatch,
  applyToMatching = false,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const existing = sheet.dataValidations ?? [];
  const target = existing.find(r => r.id === ruleId);
  requireDocument(target, 'The data validation rule no longer exists.');
  for (const area of (patch.sqref ?? target.sqref)) {
    assertSheetUnlockedForEdit(sheet, area, unlockedRangesForSheet(basis, sheet.id));
  }

  const next: DataValidationRule[] = [];
  for (const rule of existing) {
    const isTarget = rule.id === ruleId;
    const shouldUpdate = isTarget || (applyToMatching && dataValidationSettingsEqual(rule, target));
    if (!shouldUpdate) {
      next.push(rule);
      continue;
    }
    const merged: DataValidationRule = {
      ...rule,
      ...patch,
      id: rule.id,
      sqref: isTarget && patch.sqref ? patch.sqref : rule.sqref,
    };
    if (hasRuleEffect(merged)) {
      next.push(merged);
    }
  }
  return {
    kind: 'structure',
    label: 'Update data validation',
    document: replaceSheetDataValidations(basis.document, sheetId, next),
  };
}

/** Clears all data validation rules on the sheet or subtracts `scope.ranges` from existing rules. */
export function clearDataValidation(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  scope: 'sheet' | { readonly ranges: readonly CellExtent[] },
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  if (scope === 'sheet') {
    for (const rule of sheet.dataValidations ?? []) {
      for (const area of rule.sqref) {
        assertSheetUnlockedForEdit(sheet, area, unlockedRangesForSheet(basis, sheet.id));
      }
    }
    return {
      kind: 'structure',
      label: 'Clear data validation',
      document: replaceSheetDataValidations(basis.document, sheetId, []),
    };
  }
  for (const area of scope.ranges) {
    assertSheetUnlockedForEdit(sheet, area, unlockedRangesForSheet(basis, sheet.id));
  }
  const remaining = clearDataValidationsInExtents(sheet.dataValidations, scope.ranges);
  return {
    kind: 'structure',
    label: 'Clear data validation',
    document: replaceSheetDataValidations(basis.document, sheetId, remaining),
  };
}

export interface ValidatePendingEditOptions {
  readonly locale?: string;
  readonly clock?: () => Date;
  readonly random?: () => number;
  readonly autoDecimalPlaces?: number | undefined;
  readonly numberSeparators?: import('../core/formats/cell-format').NumberSeparators | undefined;
  readonly allowCanonicalDot?: boolean | undefined;
}

/** Validates raw user entry text against the active cell's data validation rule prior to commit. */
export function validatePendingCellEdit(
  document: WorkbookDocument,
  sheetId: DocumentId,
  coord: Coordinate,
  rawText: string,
  options?: ValidatePendingEditOptions,
): PendingValidationOutcome {
  const sheet = document.sheets.find(s => s.id === sheetId);
  if (!sheet) return { allowed: true };
  const rule = findDataValidationAt(sheet, coord);
  if (!rule || rule.showErrorMessage === false) return { allowed: true };
  const existing = findCell(sheet, coord);
  const style = resolvedCellStyle(sheet, coord, existing);
  const content = parseEntry(rawText, style, options?.locale, {
    makeId: () => '__dv_pending__',
    existing: existing?.content,
    ...(options?.autoDecimalPlaces !== undefined ? { autoDecimalPlaces: options.autoDecimalPlaces } : {}),
    ...(options?.numberSeparators !== undefined ? { numberSeparators: options.numberSeparators } : {}),
    ...(options?.allowCanonicalDot !== undefined ? { allowCanonicalDot: options.allowCanonicalDot } : {}),
  });
  const evalResult: DataValidationEvalResult = evaluateDataValidationCell(
    document,
    sheetId,
    coord,
    { content },
    rule,
    options,
  );
  if (evalResult.valid) return { allowed: true };
  return {
    allowed: false,
    rule: evalResult.rule,
    errorStyle: evalResult.errorStyle,
    title: evalResult.title,
    message: evalResult.message,
  };
}

export interface CommitValidatedEditOptions extends ValidatePendingEditOptions {
  readonly confirmWarning?: boolean;
  /** Replace authored rich text. Omit `richText` to clear it. */
  readonly replaceRichText?: boolean;
  readonly richText?: readonly CellTextRun[];
}

/**
 * Validates and builds a cell edit command for a single-cell entry.
 * Rejects `'stop'` violations unconditionally, and `'warning'`/`'information'` violations unless `confirmWarning` is true.
 */
export function commitValidatedCellEdit(
  basis: WorkbookSnapshot,
  target: CellReference,
  rawText: string,
  makeId: IdFactory,
  options?: CommitValidatedEditOptions,
): CommitValidatedEditResult {
  const sheet = sheetById(basis.document, target.sheetId);
  assertSheetUnlockedForEdit(sheet, { row: target.row, column: target.column, rows: 1, columns: 1 }, unlockedRangesForSheet(basis, sheet.id));
  const validation = validatePendingCellEdit(basis.document, target.sheetId, target, rawText, options);
  if (!validation.allowed && (validation.errorStyle === 'stop' || !options?.confirmWarning)) {
    return { ok: false, violation: validation };
  }
  const existing = findCell(sheet, target);
  const style = resolvedCellStyle(sheet, target, existing);
  const formulaText = style?.numberFormat !== '@' && rawText.startsWith('=');
  const styledRuns = options?.replaceRichText && !formulaText
    ? normalizeCellTextRuns(options.richText ?? [], style)
    : undefined;
  let content = parseEntry(rawText, style, options?.locale, {
    makeId,
    existing: existing?.content,
    ...(options?.autoDecimalPlaces !== undefined ? { autoDecimalPlaces: options.autoDecimalPlaces } : {}),
    ...(options?.numberSeparators !== undefined ? { numberSeparators: options.numberSeparators } : {}),
    ...(options?.allowCanonicalDot !== undefined ? { allowCanonicalDot: options.allowCanonicalDot } : {}),
  });
  if (styledRuns && content.kind !== 'text' && rawText !== '') {
    content = { kind: 'text', value: rawText };
  }
  const isGeneral = !style?.numberFormat || /^general$/iu.test(style.numberFormat);
  const inferredFormat = isGeneral
    ? content.kind === 'formula'
      ? inferFormulaNumberFormat(basis.document, target.sheetId, content.source, options?.locale)
      : content.kind === 'number'
        ? inferEntryNumberFormat(rawText, style, options?.numberSeparators, options?.locale)
        : undefined
    : undefined;
  const quotePrefixed = isQuotePrefixedEntry(rawText, style) && content.kind === 'text';
  const hadQuotePrefix = Boolean(existing?.style?.quotePrefix);
  const quotePrefixChanged = quotePrefixed !== hadQuotePrefix;
  const updateStyle = Boolean(inferredFormat) || quotePrefixChanged;
  let nextStyle: CellStyle | undefined;
  if (updateStyle) {
    const baseStyle = inferredFormat ? { ...style, numberFormat: inferredFormat } : existing?.style;
    if (quotePrefixed) {
      nextStyle = { ...baseStyle, quotePrefix: true };
    } else if (baseStyle) {
      const { quotePrefix: _removed, ...rest } = baseStyle;
      nextStyle = Object.keys(rest).length > 0 ? rest : undefined;
    }
  }
  return {
    ok: true,
    command: {
      kind: 'set-cells',
      label: 'Edit cell',
      edits: [{
        target,
        content,
        ...(updateStyle ? { preserveStyle: false as const, ...(nextStyle !== undefined ? { style: nextStyle } : {}) } : {}),
        ...(options?.replaceRichText ? {
          preserveRichText: false as const,
          ...(content.kind === 'text' && styledRuns ? { richText: styledRuns } : {}),
        } : {}),
      }],
    },
  };
}
