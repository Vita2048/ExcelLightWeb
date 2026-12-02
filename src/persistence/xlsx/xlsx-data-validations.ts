import type { Element } from '@xmldom/xmldom';
import {
  dataValidationErrorStyles,
  dataValidationImeModes,
  dataValidationLimits,
  dataValidationOperators,
  dataValidationTypes,
  operatorRequiresSecondFormula,
  ruleRequiresOperator,
  type DataValidationErrorStyle,
  type DataValidationImeMode,
  type DataValidationOperator,
  type DataValidationRule,
  type DataValidationType,
} from '../../core/data-validation';
import { columnLetters, parseFormula, referenceBox } from '../../core/formula-references';
import type { CellExtent, IdFactory, SheetDocument } from '../../core/workbook';
import { validateExtent } from '../../core/workbook-validation';
import { x14Namespace, xmNamespace } from './xlsx-conditional-formats';
import { addXlfnPrefixes, stripXlfnPrefixes } from './xlsx-formulas';
import { exchangeCodes, XlsxReport } from './xlsx-report';
import { attr, childElements, escapeAttribute, escapeText, firstChild, isTruthyAttribute, textOf } from './xlsx-xml';

export const dataValidationX14ExtensionUri = '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}';

const typeSet = new Set<string>(dataValidationTypes);
const operatorSet = new Set<string>(dataValidationOperators);
const errorStyleSet = new Set<string>(dataValidationErrorStyles);
const imeModeSet = new Set<string>(dataValidationImeModes);
const numericLiteralPattern = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu;

function parseSqref(raw: string | undefined, report: XlsxReport): CellExtent[] | undefined {
  if (!raw) return undefined;
  const tokens = raw.trim().split(/\s+/u).filter(Boolean);
  if (tokens.length === 0) return undefined;
  if (tokens.length > dataValidationLimits.areasPerRule) {
    report.add(exchangeCodes.validations, 'Some data validation rules had more target ranges than supported.');
  }
  const extents: CellExtent[] = [];
  for (const token of tokens.slice(0, dataValidationLimits.areasPerRule)) {
    const bang = token.lastIndexOf('!');
    const body = bang >= 0 ? token.slice(bang + 1) : token;
    const source = '=' + body;
    let parsed: ReturnType<typeof parseFormula> | undefined;
    try { parsed = parseFormula(source); } catch { /* ignore */ }
    const ref = parsed?.expression.kind === 'reference' ? parsed.expression.reference : undefined;
    if (!ref || ref.first.row === undefined || ref.first.column === undefined ||
      source.slice(1, ref.start).trim() !== '' || source.slice(ref.end).trim() !== '') {
      report.add(exchangeCodes.validations, 'Some unsupported or malformed data validation ranges were omitted.');
      continue;
    }
    const box = referenceBox(ref);
    const extent: CellExtent = {
      row: box.top,
      column: box.left,
      rows: box.bottom - box.top + 1,
      columns: box.right - box.left + 1,
    };
    try {
      validateExtent(extent);
      extents.push(extent);
    } catch {
      report.add(exchangeCodes.validations, 'Some out-of-bounds data validation ranges were omitted.');
    }
  }
  return extents.length > 0 ? extents : undefined;
}

function formatSqref(areas: readonly CellExtent[]): string {
  return areas.map(area => {
    const start = `${columnLetters(area.column)}${area.row}`;
    if (area.rows === 1 && area.columns === 1) return start;
    const end = `${columnLetters(area.column + area.columns - 1)}${area.row + area.rows - 1}`;
    return `${start}:${end}`;
  }).join(' ');
}

function normalizeImportedFormula(raw: string | undefined, type: DataValidationType): string | undefined {
  if (raw === undefined) return undefined;
  const trimmed = raw.trim();
  if (!trimmed) return undefined;
  if (type === 'list' && trimmed.startsWith('"') && trimmed.endsWith('"') && trimmed.length >= 2) {
    return trimmed;
  }
  if (type !== 'list' && type !== 'custom' && numericLiteralPattern.test(trimmed)) {
    return trimmed;
  }
  const body = trimmed.startsWith('=') ? trimmed.slice(1) : trimmed;
  const stripped = stripXlfnPrefixes('=' + body);
  return stripped.startsWith('=') ? stripped : '=' + stripped;
}

function serializeExportFormula(raw: string | undefined, type: DataValidationType): string | undefined {
  if (raw === undefined) return undefined;
  const trimmed = raw.trim();
  if (!trimmed) return undefined;
  if (type === 'list' && !trimmed.startsWith('=')) {
    if (trimmed.startsWith('"') && trimmed.endsWith('"') && trimmed.length >= 2) return trimmed;
    return `"${trimmed.replaceAll('"', '""')}"`;
  }
  if (trimmed.startsWith('=')) {
    const prefixed = addXlfnPrefixes(trimmed);
    return prefixed.startsWith('=') ? prefixed.slice(1) : prefixed;
  }
  return trimmed;
}

function hasCrossSheetReference(raw: string | undefined, type: DataValidationType): boolean {
  if (!raw) return false;
  const trimmed = raw.trim();
  if (!trimmed) return false;
  if (type === 'list' && !trimmed.startsWith('=')) return false;
  if (type !== 'list' && type !== 'custom' && numericLiteralPattern.test(trimmed)) return false;
  const source = trimmed.startsWith('=') ? trimmed : '=' + trimmed;
  try {
    const parsed = parseFormula(source);
    if (parsed.references.some(ref => ref.sheet !== undefined)) return true;
  } catch {
    // Fall back to scanning for `!` outside double quotes if formula is exotic.
  }
  let inDouble = false;
  for (let i = 0; i < source.length; i++) {
    const ch = source[i]!;
    if (ch === '"') {
      if (inDouble && source[i + 1] === '"') { i++; continue; }
      inDouble = !inDouble;
    } else if (!inDouble && ch === '!') {
      return true;
    }
  }
  return false;
}

function clampText(raw: string | undefined, limit: number): string | undefined {
  if (raw === undefined) return undefined;
  return raw.length > limit ? raw.slice(0, limit) : raw;
}

function parseValidationElement(
  node: Element,
  isX14: boolean,
  makeId: IdFactory,
  report: XlsxReport,
): DataValidationRule | undefined {
  const allowedChildren = isX14 ? new Set(['formula1', 'formula2', 'sqref']) : new Set(['formula1', 'formula2']);
  for (const child of childElements(node)) {
    if (!allowedChildren.has(child.localName ?? '')) {
      report.add(exchangeCodes.validations, 'Some unsupported or malformed data validation elements were omitted.');
      return undefined;
    }
  }

  const rawType = attr(node, 'type');
  const mappedType = !rawType || rawType === 'none' ? 'any' : rawType;
  if (!typeSet.has(mappedType)) {
    report.add(exchangeCodes.validations, `Unsupported data validation type "${rawType}" was omitted.`);
    return undefined;
  }
  const type = mappedType as DataValidationType;

  const rawSqref = isX14 ? textOf(firstChild(node, 'sqref')) : attr(node, 'sqref');
  const sqref = parseSqref(rawSqref, report);
  if (!sqref) {
    report.add(exchangeCodes.validations, 'Some data validation rules without valid cell ranges were omitted.');
    return undefined;
  }

  let operator: DataValidationOperator | undefined;
  const rawOperator = attr(node, 'operator');
  if (rawOperator !== undefined) {
    if (!operatorSet.has(rawOperator)) {
      report.add(exchangeCodes.validations, `Unsupported data validation operator "${rawOperator}" was omitted.`);
      return undefined;
    }
    operator = rawOperator as DataValidationOperator;
  } else if (ruleRequiresOperator(type)) {
    operator = 'between';
  }

  let errorStyle: DataValidationErrorStyle = 'stop';
  const rawErrorStyle = attr(node, 'errorStyle');
  if (rawErrorStyle !== undefined) {
    if (!errorStyleSet.has(rawErrorStyle)) {
      report.add(exchangeCodes.validations, `Unsupported data validation error style "${rawErrorStyle}" defaulted to stop.`);
    } else {
      errorStyle = rawErrorStyle as DataValidationErrorStyle;
    }
  }

  const rawF1 = isX14
    ? textOf(firstChild(firstChild(node, 'formula1'), 'f'))
    : textOf(firstChild(node, 'formula1'));
  const rawF2 = isX14
    ? textOf(firstChild(firstChild(node, 'formula2'), 'f'))
    : textOf(firstChild(node, 'formula2'));

  const formula1 = normalizeImportedFormula(rawF1, type);
  const formula2 = normalizeImportedFormula(rawF2, type);

  if (type !== 'any' && !formula1) {
    report.add(exchangeCodes.validations, `Some "${type}" data validation rules missing formula1 were omitted.`);
    return undefined;
  }
  if (ruleRequiresOperator(type) && operatorRequiresSecondFormula(operator) && !formula2) {
    report.add(exchangeCodes.validations, `Some "${type}" data validation rules missing formula2 were omitted.`);
    return undefined;
  }

  const allowBlank = isTruthyAttribute(node, 'allowBlank');
  const showInputMessage = isTruthyAttribute(node, 'showInputMessage');
  const showErrorMessage = isTruthyAttribute(node, 'showErrorMessage');
  // In OOXML, showDropDown="1" means HIDE the dropdown arrow.
  const hideDropDown = isTruthyAttribute(node, 'showDropDown');

  const inputTitle = clampText(attr(node, 'promptTitle'), dataValidationLimits.maxTitleLength);
  const inputMessage = clampText(attr(node, 'prompt'), dataValidationLimits.maxMessageLength);
  const errorTitle = clampText(attr(node, 'errorTitle'), dataValidationLimits.maxTitleLength);
  const errorMessage = clampText(attr(node, 'error'), dataValidationLimits.maxMessageLength);
  const rawImeMode = attr(node, 'imeMode');
  const imeMode = rawImeMode && imeModeSet.has(rawImeMode) ? rawImeMode as DataValidationImeMode : undefined;

  return {
    id: makeId(),
    sqref,
    type,
    ...(ruleRequiresOperator(type) && operator ? { operator } : {}),
    ...(formula1 !== undefined ? { formula1 } : {}),
    ...(formula2 !== undefined && ruleRequiresOperator(type) && operatorRequiresSecondFormula(operator) ? { formula2 } : {}),
    allowBlank,
    ...(type === 'list' ? { showDropDown: !hideDropDown } : {}),
    showInputMessage,
    ...(inputTitle !== undefined ? { inputTitle } : {}),
    ...(inputMessage !== undefined ? { inputMessage } : {}),
    showErrorMessage,
    ...(errorStyle ? { errorStyle } : {}),
    ...(errorTitle !== undefined ? { errorTitle } : {}),
    ...(errorMessage !== undefined ? { errorMessage } : {}),
    ...(imeMode ? { imeMode } : {}),
  };
}

/** Reads standard `<dataValidations>` and `<extLst>` `<x14:dataValidations>` from a worksheet element. */
export function readSheetDataValidations(
  rawWorksheet: Element,
  makeId: IdFactory,
  report: XlsxReport,
): readonly DataValidationRule[] {
  const rules: DataValidationRule[] = [];

  for (const container of childElements(rawWorksheet, 'dataValidations')) {
    for (const item of childElements(container, 'dataValidation')) {
      const parsed = parseValidationElement(item, false, makeId, report);
      if (parsed) rules.push(parsed);
    }
  }

  const wsExtLst = firstChild(rawWorksheet, 'extLst');
  for (const ext of childElements(wsExtLst, 'ext')) {
    if (attr(ext, 'uri') !== dataValidationX14ExtensionUri) continue;
    for (const container of childElements(ext, 'dataValidations')) {
      for (const item of childElements(container, 'dataValidation')) {
        const parsed = parseValidationElement(item, true, makeId, report);
        if (parsed) rules.push(parsed);
      }
    }
  }

  if (rules.length > dataValidationLimits.rulesPerSheet) {
    report.add(exchangeCodes.validations,
      `Worksheet contained more than ${dataValidationLimits.rulesPerSheet} data validation rules; excess rules were omitted.`);
    return rules.slice(0, dataValidationLimits.rulesPerSheet);
  }
  return rules;
}

function serializeCommonAttributes(rule: DataValidationRule): string[] {
  const attrs: string[] = [];
  attrs.push(`type="${rule.type === 'any' ? 'none' : rule.type}"`);
  if (rule.errorStyle && rule.errorStyle !== 'stop') attrs.push(`errorStyle="${rule.errorStyle}"`);
  if (rule.imeMode && rule.imeMode !== 'noControl') attrs.push(`imeMode="${rule.imeMode}"`);
  if (ruleRequiresOperator(rule.type) && rule.operator && rule.operator !== 'between') {
    attrs.push(`operator="${rule.operator}"`);
  }
  if (rule.allowBlank !== false) attrs.push('allowBlank="1"');
  // In OOXML, showDropDown="1" means HIDE the in-cell dropdown arrow.
  if (rule.type === 'list' && rule.showDropDown === false) attrs.push('showDropDown="1"');
  if (rule.showInputMessage === true || (rule.showInputMessage !== false && (rule.inputTitle || rule.inputMessage))) {
    attrs.push('showInputMessage="1"');
  }
  if (rule.showErrorMessage !== false) attrs.push('showErrorMessage="1"');
  if (rule.errorTitle) attrs.push(`errorTitle="${escapeAttribute(rule.errorTitle)}"`);
  if (rule.errorMessage) attrs.push(`error="${escapeAttribute(rule.errorMessage)}"`);
  if (rule.inputTitle) attrs.push(`promptTitle="${escapeAttribute(rule.inputTitle)}"`);
  if (rule.inputMessage) attrs.push(`prompt="${escapeAttribute(rule.inputMessage)}"`);
  return attrs;
}

/** Serializes `sheet.dataValidations` into standard `<dataValidations>` XML and optional `<extLst>` `<x14:dataValidations>`. */
export function writeSheetDataValidations(
  sheet: SheetDocument,
): { readonly standardXml: string; readonly extXml: string } {
  const rules = sheet.dataValidations ?? [];
  if (rules.length === 0) return { standardXml: '', extXml: '' };

  const standardNodes: string[] = [];
  const x14Nodes: string[] = [];

  for (const rule of rules) {
    const f1 = serializeExportFormula(rule.formula1, rule.type);
    const f2 = ruleRequiresOperator(rule.type) && operatorRequiresSecondFormula(rule.operator)
      ? serializeExportFormula(rule.formula2, rule.type)
      : undefined;
    const isX14 = hasCrossSheetReference(rule.formula1, rule.type) || hasCrossSheetReference(rule.formula2, rule.type);
    const attrs = serializeCommonAttributes(rule);
    const sqref = escapeText(formatSqref(rule.sqref));

    if (isX14) {
      const children: string[] = [];
      if (f1 !== undefined) children.push(`<x14:formula1><xm:f>${escapeText(f1)}</xm:f></x14:formula1>`);
      if (f2 !== undefined) children.push(`<x14:formula2><xm:f>${escapeText(f2)}</xm:f></x14:formula2>`);
      children.push(`<xm:sqref>${sqref}</xm:sqref>`);
      x14Nodes.push(`<x14:dataValidation ${attrs.join(' ')}>${children.join('')}</x14:dataValidation>`);
    } else {
      attrs.push(`sqref="${sqref}"`);
      const children: string[] = [];
      if (f1 !== undefined) children.push(`<formula1>${escapeText(f1)}</formula1>`);
      if (f2 !== undefined) children.push(`<formula2>${escapeText(f2)}</formula2>`);
      const body = children.join('');
      standardNodes.push(body ? `<dataValidation ${attrs.join(' ')}>${body}</dataValidation>` : `<dataValidation ${attrs.join(' ')}/>`);
    }
  }

  const standardXml = standardNodes.length > 0
    ? `<dataValidations count="${standardNodes.length}">${standardNodes.join('')}</dataValidations>`
    : '';
  const extXml = x14Nodes.length > 0
    ? `<ext uri="${dataValidationX14ExtensionUri}" xmlns:x14="${x14Namespace}">` +
      `<x14:dataValidations count="${x14Nodes.length}" xmlns:xm="${xmNamespace}">${x14Nodes.join('')}</x14:dataValidations></ext>`
    : '';

  return { standardXml, extXml };
}
