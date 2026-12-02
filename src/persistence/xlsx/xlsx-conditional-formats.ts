import type { Element } from '@xmldom/xmldom';
import {
  cellIsOperators,
  conditionalFormatLimits,
  dataBarAxisPositions,
  dataBarDirections,
  dateTimePeriods,
  defaultIconSetThresholds,
  iconSetCount,
  iconSetNames,
  normalizeDxfStyle,
  normalizeRulePriorities,
  type AboveAverageConditionalFormatRule,
  type CellIsConditionalFormatRule,
  type CellIsOperator,
  type CfvoThreshold,
  type CfvoType,
  type ColorScaleConditionalFormatRule,
  type ColorScaleStop,
  type ConditionalFormatRule,
  type DataBarAxisPosition,
  type DataBarConditionalFormatRule,
  type DataBarDirection,
  type DateTimePeriod,
  type DuplicateUniqueConditionalFormatRule,
  type FormulaConditionalFormatRule,
  type IconSetConditionalFormatRule,
  type IconSetName,
  type IconSetThreshold,
  type TextConditionalFormatRule,
  type TopBottomConditionalFormatRule,
} from '../../core/conditional-format';
import { columnLetters, parseFormula, referenceBox } from '../../core/formula-references';
import { type CellExtent, type CellStyle, type IdFactory, type SheetDocument } from '../../core/workbook';
import { validateExtent } from '../../core/workbook-validation';
import { addXlfnPrefixes, stripXlfnPrefixes } from './xlsx-formulas';
import { exchangeCodes, XlsxReport } from './xlsx-report';
import { readDxfElement, type ReadStyles } from './xlsx-styles';
import { attr, childElements, escapeAttribute, escapeText, firstChild, isTruthyAttribute, textOf } from './xlsx-xml';

export const x14Namespace = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
export const xmNamespace = 'http://schemas.microsoft.com/office/excel/2006/main';
export const cfX14ExtensionUri = '{78C0D931-6437-407d-A8EE-F0AAD7539E65}';
export const cfRuleX14IdExtensionUri = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';

const modernX14IconSets = new Set<IconSetName>(['3Triangles', '3Stars', '5Boxes']);
const cellIsSet = new Set<string>(cellIsOperators);
const datePeriodSet = new Set<string>(dateTimePeriods);
const iconSetNameSet = new Set<string>(iconSetNames);
const axisPositionSet = new Set<string>(dataBarAxisPositions);
const directionSet = new Set<string>(dataBarDirections);

function parseSqref(raw: string | undefined, report: XlsxReport): CellExtent[] | undefined {
  if (!raw) return undefined;
  const tokens = raw.trim().split(/\s+/u).filter(Boolean);
  if (tokens.length === 0) return undefined;
  if (tokens.length > conditionalFormatLimits.areasPerRule) {
    report.add(exchangeCodes.conditionalFormats, 'Conditional formatting rule had more target ranges than supported.');
  }
  const extents: CellExtent[] = [];
  for (const token of tokens.slice(0, conditionalFormatLimits.areasPerRule)) {
    const bang = token.lastIndexOf('!');
    const body = bang >= 0 ? token.slice(bang + 1) : token;
    const source = '=' + body;
    let parsed: ReturnType<typeof parseFormula> | undefined;
    try { parsed = parseFormula(source); } catch { /* ignore */ }
    const ref = parsed?.expression.kind === 'reference' ? parsed.expression.reference : undefined;
    if (!ref || ref.first.row === undefined || ref.first.column === undefined ||
      source.slice(1, ref.start).trim() !== '' || source.slice(ref.end).trim() !== '') {
      report.add(exchangeCodes.conditionalFormats, 'Some unsupported or malformed conditional formatting ranges were omitted.');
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
      report.add(exchangeCodes.conditionalFormats, 'Some out-of-bounds conditional formatting ranges were omitted.');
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

function readRgbHex(element: Element | undefined, report: XlsxReport, fallback?: string): string | undefined {
  if (!element) return fallback;
  const rgb = attr(element, 'rgb');
  if (rgb) {
    const match = /^(?:[0-9a-fA-F]{2})?([0-9a-fA-F]{6})$/u.exec(rgb);
    if (match?.[1]) return match[1].toUpperCase();
  }
  report.add(exchangeCodes.conditionalFormats, 'Non-RGB conditional format colors used a default color fallback.');
  return fallback;
}

function importFormulaExpression(raw: string): string {
  const stripped = stripXlfnPrefixes(raw.trim());
  return stripped.startsWith('=') ? stripped : `=${stripped}`;
}

function importCellIsOperand(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  if (trimmed.startsWith('=')) return `=${stripXlfnPrefixes(trimmed.slice(1))}`;
  if (/^"(?:[^"]|"")*"$/u.test(trimmed)) return trimmed;
  const upper = trimmed.toUpperCase();
  if (upper === 'TRUE' || upper === 'FALSE') return upper;
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(trimmed)) return trimmed;
  if (/^\d{4}-\d{1,2}-\d{1,2}$/u.test(trimmed)) return trimmed;
  if (/^[+-]?[$€£¥]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?%?$/u.test(trimmed)) return trimmed;

  const unprefixed = stripXlfnPrefixes(trimmed);
  try {
    const parsed = parseFormula('=' + unprefixed);
    const kind = parsed.expression.kind;
    if (kind === 'reference' || kind === 'call' || kind === 'binary' || kind === 'unary') {
      return `=${unprefixed}`;
    }
  } catch {
    // Plain literal text without quotes
  }
  return trimmed;
}

function exportFormulaText(value: string): string {
  const trimmed = value.trim();
  const body = trimmed.startsWith('=') ? trimmed.slice(1) : trimmed;
  return addXlfnPrefixes(body);
}

function readStandardCfvo(element: Element): CfvoThreshold | undefined {
  const rawType = attr(element, 'type');
  if (!rawType) return undefined;
  const validTypes = new Set<string>(['min', 'max', 'autoMin', 'autoMax', 'num', 'percent', 'percentile', 'formula']);
  if (!validTypes.has(rawType)) return undefined;
  const type = rawType as CfvoType;
  const val = attr(element, 'val');
  if (type === 'min' || type === 'max' || type === 'autoMin' || type === 'autoMax') {
    return { type };
  }
  const value = type === 'formula' && val ? importFormulaExpression(val) : (val ?? '0');
  return { type, value };
}

function readX14Cfvo(element: Element): CfvoThreshold | undefined {
  const rawType = attr(element, 'type');
  if (!rawType) return undefined;
  const validTypes = new Set<string>(['min', 'max', 'autoMin', 'autoMax', 'num', 'percent', 'percentile', 'formula']);
  if (!validTypes.has(rawType)) return undefined;
  const type = rawType as CfvoType;
  if (type === 'min' || type === 'max' || type === 'autoMin' || type === 'autoMax') {
    return { type };
  }
  const fNode = firstChild(element, 'f');
  const rawVal = textOf(fNode)?.trim() ?? attr(element, 'val') ?? '0';
  const value = type === 'formula' ? importFormulaExpression(rawVal) : rawVal;
  return { type, value };
}

function readRuleX14Id(ruleEl: Element): string | undefined {
  const extLst = firstChild(ruleEl, 'extLst');
  for (const ext of childElements(extLst, 'ext')) {
    if (attr(ext, 'uri') !== cfRuleX14IdExtensionUri) continue;
    const idEl = firstChild(ext, 'id');
    const raw = textOf(idEl)?.trim();
    if (raw) return raw.toUpperCase();
  }
  return undefined;
}

function extractTextFromFormula(formula: string | undefined, operator: string): string | undefined {
  if (!formula) return undefined;
  if (operator === 'beginsWith') {
    const m = /^LEFT\([^,]+,\s*\d+\)\s*=\s*"((?:[^"]|"")*)"$/iu.exec(formula.trim());
    if (m?.[1] !== undefined) return m[1].replaceAll('""', '"');
  }
  if (operator === 'endsWith') {
    const m = /^RIGHT\([^,]+,\s*\d+\)\s*=\s*"((?:[^"]|"")*)"$/iu.exec(formula.trim());
    if (m?.[1] !== undefined) return m[1].replaceAll('""', '"');
  }
  const search = /(?:SEARCH|FIND)\(\s*"((?:[^"]|"")*)"/iu.exec(formula);
  if (search?.[1] !== undefined) return search[1].replaceAll('""', '"');
  return undefined;
}

function parseIconThresholds(cfvos: readonly Element[], x14Mode: boolean, iconSet: IconSetName, report: XlsxReport): readonly IconSetThreshold[] {
  const expected = iconSetCount(iconSet);
  const sliced = cfvos.length >= expected ? cfvos.slice(1, expected) : cfvos;
  const thresholds: IconSetThreshold[] = [];
  for (const el of sliced) {
    const parsed = x14Mode ? readX14Cfvo(el) : readStandardCfvo(el);
    if (!parsed || (parsed.type !== 'num' && parsed.type !== 'percent' && parsed.type !== 'percentile' && parsed.type !== 'formula')) {
      report.add(exchangeCodes.conditionalFormats, 'Unsupported icon set threshold type used defaults.');
      return defaultIconSetThresholds(iconSet);
    }
    const gteAttr = attr(el, 'gte');
    thresholds.push({
      type: parsed.type,
      value: parsed.value ?? '0',
      gte: gteAttr !== '0' && gteAttr !== 'false',
    });
  }
  return thresholds.length === expected - 1 ? thresholds : defaultIconSetThresholds(iconSet);
}

interface ParsedRuleEntry {
  readonly rule: ConditionalFormatRule;
  readonly x14Id?: string;
}

function parseStandardRule(
  ruleEl: Element,
  appliesTo: readonly CellExtent[],
  fallbackPriority: number,
  styles: ReadStyles,
  makeId: IdFactory,
  report: XlsxReport,
): ParsedRuleEntry | undefined {
  const type = attr(ruleEl, 'type');
  if (!type) {
    report.add(exchangeCodes.conditionalFormats, 'Some conditional formatting rules had no type and were omitted.');
    return undefined;
  }
  const priorityRaw = Number(attr(ruleEl, 'priority'));
  const priority = Number.isInteger(priorityRaw) && priorityRaw >= 1 ? priorityRaw : fallbackPriority;
  const stopIfTrue = isTruthyAttribute(ruleEl, 'stopIfTrue');
  const dxfRaw = attr(ruleEl, 'dxfId');
  const dxfId = dxfRaw !== undefined ? Number(dxfRaw) : undefined;
  const dxf = normalizeDxfStyle(styles.dxfStyle(Number.isInteger(dxfId) ? dxfId : undefined) ?? {});
  const formulas = childElements(ruleEl, 'formula').map(f => textOf(f) ?? '');
  const base = { id: makeId(), priority, ...(stopIfTrue ? { stopIfTrue: true } : {}), appliesTo };
  const x14Id = readRuleX14Id(ruleEl);

  switch (type) {
    case 'cellIs': {
      const op = attr(ruleEl, 'operator');
      if (!op || !cellIsSet.has(op) || !formulas[0]) {
        report.add(exchangeCodes.conditionalFormats, 'Some incomplete conditional formatting rules were omitted.');
        return undefined;
      }
      const operator = op as CellIsOperator;
      const formula1 = importCellIsOperand(formulas[0]);
      if ((operator === 'between' || operator === 'notBetween') && !formulas[1]) {
        report.add(exchangeCodes.conditionalFormats, 'Some incomplete between conditional formatting rules were omitted.');
        return undefined;
      }
      const rule: CellIsConditionalFormatRule = {
        ...base,
        kind: 'cellIs',
        operator,
        formula1,
        ...((operator === 'between' || operator === 'notBetween') && formulas[1]
          ? { formula2: importCellIsOperand(formulas[1]) }
          : {}),
        dxf,
      };
      return { rule, ...(x14Id ? { x14Id } : {}) };
    }
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith': {
      const text = attr(ruleEl, 'text') ?? extractTextFromFormula(formulas[0], type);
      if (text === undefined) {
        report.add(exchangeCodes.conditionalFormats, 'Some incomplete text conditional formatting rules were omitted.');
        return undefined;
      }
      const rule: TextConditionalFormatRule = { ...base, kind: 'text', operator: type, text, dxf };
      return { rule };
    }
    case 'containsBlanks':
    case 'notContainsBlanks':
    case 'containsErrors':
    case 'notContainsErrors': {
      const rule: TextConditionalFormatRule = { ...base, kind: 'text', operator: type, dxf };
      return { rule };
    }
    case 'timePeriod': {
      const tp = attr(ruleEl, 'timePeriod');
      if (!tp || !datePeriodSet.has(tp)) {
        report.add(exchangeCodes.conditionalFormats, 'Some unsupported date conditional formatting rules were omitted.');
        return undefined;
      }
      return { rule: { ...base, kind: 'dateOccurring', timePeriod: tp as DateTimePeriod, dxf } };
    }
    case 'duplicateValues':
    case 'uniqueValues': {
      const rule: DuplicateUniqueConditionalFormatRule = {
        ...base,
        kind: 'duplicateUnique',
        mode: type === 'uniqueValues' ? 'unique' : 'duplicate',
        dxf,
      };
      return { rule };
    }
    case 'top10': {
      const rankRaw = Number(attr(ruleEl, 'rank') ?? '10');
      const rank = Number.isInteger(rankRaw) && rankRaw >= 1 ? rankRaw : 10;
      const rule: TopBottomConditionalFormatRule = {
        ...base,
        kind: 'topBottom',
        rank,
        bottom: isTruthyAttribute(ruleEl, 'bottom'),
        percent: isTruthyAttribute(ruleEl, 'percent'),
        dxf,
      };
      return { rule };
    }
    case 'aboveAverage': {
      const aboveRaw = attr(ruleEl, 'aboveAverage');
      const above = aboveRaw !== '0' && aboveRaw !== 'false';
      const stdDevRaw = attr(ruleEl, 'stdDev');
      const stdDevNum = stdDevRaw !== undefined ? Number(stdDevRaw) : undefined;
      const stdDev = stdDevNum === 1 || stdDevNum === 2 || stdDevNum === 3 ? stdDevNum : undefined;
      const rule: AboveAverageConditionalFormatRule = {
        ...base,
        kind: 'aboveAverage',
        above,
        ...(isTruthyAttribute(ruleEl, 'equalAverage') ? { equalAverage: true } : {}),
        ...(stdDev !== undefined ? { stdDev } : {}),
        dxf,
      };
      return { rule };
    }
    case 'expression': {
      if (!formulas[0]) {
        report.add(exchangeCodes.conditionalFormats, 'Some incomplete formula conditional formatting rules were omitted.');
        return undefined;
      }
      const rule: FormulaConditionalFormatRule = {
        ...base,
        kind: 'formula',
        formula: importFormulaExpression(formulas[0]),
        dxf,
      };
      return { rule };
    }
    case 'colorScale': {
      const csEl = firstChild(ruleEl, 'colorScale');
      const cfvos = childElements(csEl, 'cfvo').map(readStandardCfvo).filter((c): c is CfvoThreshold => c !== undefined);
      const colors = childElements(csEl, 'color').map(c => readRgbHex(c, report, 'FFFFFF')!);
      if ((cfvos.length !== 2 && cfvos.length !== 3) || colors.length !== cfvos.length) {
        report.add(exchangeCodes.conditionalFormats, 'Some malformed color scale conditional formatting rules were omitted.');
        return undefined;
      }
      const stops = cfvos.map((cfvo, i) => ({ ...cfvo, color: colors[i]! }));
      const rule: ColorScaleConditionalFormatRule = {
        id: makeId(),
        priority,
        appliesTo,
        kind: 'colorScale',
        stops: stops as unknown as ColorScaleConditionalFormatRule['stops'],
      };
      return { rule };
    }
    case 'dataBar': {
      const dbEl = firstChild(ruleEl, 'dataBar');
      const cfvos = childElements(dbEl, 'cfvo').map(readStandardCfvo).filter((c): c is CfvoThreshold => c !== undefined);
      const colorEl = firstChild(dbEl, 'color');
      const color = readRgbHex(colorEl, report, '638EC6')!;
      if (cfvos.length < 2) {
        report.add(exchangeCodes.conditionalFormats, 'Some malformed data bar conditional formatting rules were omitted.');
        return undefined;
      }
      const showValAttr = attr(dbEl, 'showValue');
      const showValue = showValAttr === '0' || showValAttr === 'false' ? false : undefined;
      const rule: DataBarConditionalFormatRule = {
        id: makeId(),
        priority,
        appliesTo,
        kind: 'dataBar',
        min: cfvos[0]!,
        max: cfvos[1]!,
        color,
        negativeColor: 'FF0000',
        axisPosition: 'automatic',
        ...(showValue === false ? { showValue: false } : {}),
      };
      return { rule, ...(x14Id ? { x14Id } : {}) };
    }
    case 'iconSet': {
      const isEl = firstChild(ruleEl, 'iconSet');
      const rawName = attr(isEl, 'iconSet') ?? '3TrafficLights1';
      if (!iconSetNameSet.has(rawName)) {
        report.add(exchangeCodes.conditionalFormats, 'Some unsupported icon sets were omitted.');
        return undefined;
      }
      const iconSet = rawName as IconSetName;
      if (isEl && isTruthyAttribute(isEl, 'custom')) {
        report.add(exchangeCodes.conditionalFormats, 'Custom per-icon conditional format overrides were simplified to standard thresholds.');
      }
      const cfvos = childElements(isEl, 'cfvo');
      const thresholds = parseIconThresholds(cfvos, false, iconSet, report);
      const showValAttr = attr(isEl, 'showValue');
      const showIconOnly = showValAttr === '0' || showValAttr === 'false';
      const rule: IconSetConditionalFormatRule = {
        id: makeId(),
        priority,
        appliesTo,
        kind: 'iconSet',
        iconSet,
        thresholds,
        ...(isEl && isTruthyAttribute(isEl, 'reverse') ? { reverse: true } : {}),
        ...(showIconOnly ? { showIconOnly: true } : {}),
      };
      return { rule };
    }
    default:
      report.add(exchangeCodes.conditionalFormats, 'Some unsupported conditional formatting rule types were omitted.');
      return undefined;
  }
}

function mergeX14DataBar(
  base: DataBarConditionalFormatRule,
  dbEl: Element,
  report: XlsxReport,
): DataBarConditionalFormatRule {
  const cfvos = childElements(dbEl, 'cfvo').map(readX14Cfvo).filter((c): c is CfvoThreshold => c !== undefined);
  const min = cfvos[0] ?? base.min;
  const max = cfvos[1] ?? base.max;
  const gradientAttr = attr(dbEl, 'gradient');
  const fillType = gradientAttr === '0' || gradientAttr === 'false' ? 'solid' : 'gradient';
  const hasBorder = isTruthyAttribute(dbEl, 'border');
  const borderColor = hasBorder ? readRgbHex(firstChild(dbEl, 'borderColor'), report, base.color) : undefined;
  const sameNegFill = isTruthyAttribute(dbEl, 'negativeBarColorSameAsPositive');
  const negFillEl = firstChild(dbEl, 'negativeFillColor');
  const negativeColor = sameNegFill
    ? base.color
    : negFillEl
      ? readRgbHex(negFillEl, report, base.negativeColor ?? 'FF0000')
      : base.negativeColor ?? 'FF0000';
  const sameNegBorder = attr(dbEl, 'negativeBarBorderColorSameAsPositive');
  const negBorderEl = firstChild(dbEl, 'negativeBorderColor');
  const negativeBorderColor = hasBorder && (sameNegBorder === '0' || sameNegBorder === 'false')
    ? readRgbHex(negBorderEl, report, borderColor ?? base.color)
    : undefined;
  const rawAxisPos = attr(dbEl, 'axisPosition');
  const axisPosition: DataBarAxisPosition = rawAxisPos && axisPositionSet.has(rawAxisPos)
    ? (rawAxisPos as DataBarAxisPosition)
    : base.axisPosition ?? 'automatic';
  const axisColorEl = firstChild(dbEl, 'axisColor');
  const axisColor = axisPosition !== 'none' && axisColorEl ? readRgbHex(axisColorEl, report) : undefined;
  const rawDir = attr(dbEl, 'direction');
  const direction: DataBarDirection | undefined = rawDir && directionSet.has(rawDir)
    ? (rawDir as DataBarDirection)
    : base.direction;
  const showValAttr = attr(dbEl, 'showValue');
  const showValue = showValAttr !== undefined
    ? (showValAttr === '0' || showValAttr === 'false' ? false : undefined)
    : base.showValue;

  return {
    id: base.id,
    priority: base.priority,
    appliesTo: base.appliesTo,
    kind: 'dataBar',
    min,
    max,
    color: base.color,
    fillType,
    ...(borderColor ? { borderColor } : {}),
    ...(negativeColor ? { negativeColor } : {}),
    ...(negativeBorderColor ? { negativeBorderColor } : {}),
    axisPosition,
    ...(axisColor ? { axisColor } : {}),
    ...(direction ? { direction } : {}),
    ...(showValue === false ? { showValue: false } : {}),
  };
}

export function readSheetConditionalFormats(
  rawWorksheet: Element,
  styles: ReadStyles,
  makeId: IdFactory,
  report: XlsxReport,
): readonly ConditionalFormatRule[] {
  const entries: ParsedRuleEntry[] = [];
  const byX14Id = new Map<string, number>();
  let fallbackPriority = 1;

  for (const cfGroup of childElements(rawWorksheet, 'conditionalFormatting')) {
    const appliesTo = parseSqref(attr(cfGroup, 'sqref'), report);
    if (!appliesTo) {
      report.add(exchangeCodes.conditionalFormats, 'Some conditional formatting blocks without valid ranges were omitted.');
      continue;
    }
    for (const ruleEl of childElements(cfGroup, 'cfRule')) {
      const parsed = parseStandardRule(ruleEl, appliesTo, fallbackPriority++, styles, makeId, report);
      if (!parsed) continue;
      const idx = entries.length;
      entries.push(parsed);
      if (parsed.x14Id) byX14Id.set(parsed.x14Id, idx);
    }
  }

  // Parse <extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>
  const wsExtLst = firstChild(rawWorksheet, 'extLst');
  for (const ext of childElements(wsExtLst, 'ext')) {
    if (attr(ext, 'uri') !== cfX14ExtensionUri) continue;
    for (const groupContainer of childElements(ext, 'conditionalFormattings')) {
      for (const cfGroup of childElements(groupContainer, 'conditionalFormatting')) {
        const sqrefEl = firstChild(cfGroup, 'sqref');
        const groupAppliesTo = parseSqref(textOf(sqrefEl) ?? attr(cfGroup, 'sqref'), report);
        for (const xRule of childElements(cfGroup, 'cfRule')) {
          const id = attr(xRule, 'id')?.toUpperCase();
          const type = attr(xRule, 'type');
          if (id && byX14Id.has(id) && type === 'dataBar') {
            const existingIdx = byX14Id.get(id)!;
            const existingEntry = entries[existingIdx]!;
            const dbEl = firstChild(xRule, 'dataBar');
            if (existingEntry.rule.kind === 'dataBar' && dbEl) {
              entries[existingIdx] = { rule: mergeX14DataBar(existingEntry.rule, dbEl, report) };
            }
            continue;
          }
          if (!groupAppliesTo) continue;
          const priorityRaw = Number(attr(xRule, 'priority'));
          const priority = Number.isInteger(priorityRaw) && priorityRaw >= 1 ? priorityRaw : fallbackPriority++;
          const dxfEl = firstChild(xRule, 'dxf');
          const dxf = normalizeDxfStyle((dxfEl ? readDxfElement(dxfEl, report) : undefined) ?? {});

          if (type === 'iconSet') {
            const isEl = firstChild(xRule, 'iconSet');
            const rawName = attr(isEl, 'iconSet') ?? '3Triangles';
            if (!iconSetNameSet.has(rawName)) {
              report.add(exchangeCodes.conditionalFormats, 'Some unsupported x14 icon sets were omitted.');
              continue;
            }
            const iconSet = rawName as IconSetName;
            if (isEl && isTruthyAttribute(isEl, 'custom')) {
              report.add(exchangeCodes.conditionalFormats, 'Custom per-icon conditional format overrides were simplified to standard thresholds.');
            }
            const cfvos = childElements(isEl, 'cfvo');
            const thresholds = parseIconThresholds(cfvos, true, iconSet, report);
            const showValAttr = attr(isEl, 'showValue');
            const showIconOnly = showValAttr === '0' || showValAttr === 'false';
            entries.push({
              rule: {
                id: makeId(),
                priority,
                appliesTo: groupAppliesTo,
                kind: 'iconSet',
                iconSet,
                thresholds,
                ...(isEl && isTruthyAttribute(isEl, 'reverse') ? { reverse: true } : {}),
                ...(showIconOnly ? { showIconOnly: true } : {}),
              },
            });
          } else if (type === 'dataBar') {
            const dbEl = firstChild(xRule, 'dataBar');
            if (!dbEl) continue;
            const fillColor = readRgbHex(firstChild(dbEl, 'fillColor'), report, '638EC6')!;
            const baseBar: DataBarConditionalFormatRule = {
              id: makeId(),
              priority,
              appliesTo: groupAppliesTo,
              kind: 'dataBar',
              min: { type: 'autoMin' },
              max: { type: 'autoMax' },
              color: fillColor,
            };
            entries.push({ rule: mergeX14DataBar(baseBar, dbEl, report) });
          } else if (type === 'cellIs' || type === 'expression') {
            const fEl = firstChild(xRule, 'formula') ?? firstChild(xRule, 'f');
            const fText = textOf(fEl) ?? '';
            if (type === 'expression' && fText) {
              entries.push({
                rule: {
                  id: makeId(),
                  priority,
                  ...(isTruthyAttribute(xRule, 'stopIfTrue') ? { stopIfTrue: true } : {}),
                  appliesTo: groupAppliesTo,
                  kind: 'formula',
                  formula: importFormulaExpression(fText),
                  dxf,
                },
              });
            } else {
              report.add(exchangeCodes.conditionalFormats, 'Some unsupported x14 conditional formatting rules were omitted.');
            }
          } else {
            report.add(exchangeCodes.conditionalFormats, 'Some unsupported x14 conditional formatting rules were omitted.');
          }
        }
      }
    }
  }

  const all = entries.map(e => e.rule);
  if (all.length > conditionalFormatLimits.rulesPerSheet) {
    report.add(exchangeCodes.conditionalFormats, `Only the first ${conditionalFormatLimits.rulesPerSheet} conditional formatting rules were kept.`);
  }
  return normalizeRulePriorities(all.slice(0, conditionalFormatLimits.rulesPerSheet));
}

function deterministicX14Guid(index: number): string {
  const tail = String(index + 1).padStart(12, '0');
  return `{E741F3A0-CF14-4000-8000-${tail}}`;
}

function writeStandardCfvo(cfvo: CfvoThreshold, gte?: boolean): string {
  const type = cfvo.type === 'autoMin' ? 'min' : cfvo.type === 'autoMax' ? 'max' : cfvo.type;
  const gteAttr = gte === false ? ' gte="0"' : '';
  if (type === 'min' || type === 'max') return `<cfvo type="${type}"${gteAttr}/>`;
  const val = type === 'formula' ? exportFormulaText(cfvo.value ?? '') : (cfvo.value ?? '0');
  return `<cfvo type="${type}" val="${escapeAttribute(val)}"${gteAttr}/>`;
}

function writeX14Cfvo(cfvo: CfvoThreshold, gte?: boolean): string {
  const gteAttr = gte === false ? ' gte="0"' : '';
  if (cfvo.type === 'min' || cfvo.type === 'max' || cfvo.type === 'autoMin' || cfvo.type === 'autoMax') {
    return `<x14:cfvo type="${cfvo.type}"${gteAttr}/>`;
  }
  const val = cfvo.type === 'formula' ? exportFormulaText(cfvo.value ?? '') : (cfvo.value ?? '0');
  return `<x14:cfvo type="${cfvo.type}"${gteAttr}><xm:f>${escapeText(val)}</xm:f></x14:cfvo>`;
}

export function writeSheetConditionalFormats(
  sheet: SheetDocument,
  dxfIndexOf: (style: CellStyle) => number,
): { readonly standardXml: string; readonly extLstXml: string } {
  const rules = normalizeRulePriorities(sheet.conditionalFormats ?? []);
  if (rules.length === 0) return { standardXml: '', extLstXml: '' };

  const standardBlocks: string[] = [];
  const x14Blocks: string[] = [];
  let guidCounter = 0;

  for (const rule of rules) {
    const sqref = formatSqref(rule.appliesTo);
    const stopAttr = rule.stopIfTrue ? ' stopIfTrue="1"' : '';

    if (rule.kind === 'iconSet' && modernX14IconSets.has(rule.iconSet)) {
      const cfvos = ['<x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>', ...rule.thresholds.map(t => writeX14Cfvo({ type: t.type, value: t.value }, t.gte))];
      const guid = deterministicX14Guid(guidCounter++);
      x14Blocks.push(
        `<x14:conditionalFormatting xmlns:xm="${xmNamespace}">` +
        `<x14:cfRule type="iconSet" priority="${rule.priority}" id="${guid}">` +
        `<x14:iconSet iconSet="${rule.iconSet}"${rule.reverse ? ' reverse="1"' : ''}${rule.showIconOnly ? ' showValue="0"' : ''}>` +
        cfvos.join('') +
        '</x14:iconSet></x14:cfRule>' +
        `<xm:sqref>${escapeText(sqref)}</xm:sqref>` +
        '</x14:conditionalFormatting>',
      );
      continue;
    }

    switch (rule.kind) {
      case 'cellIs': {
        const dxfId = dxfIndexOf(rule.dxf);
        const f1 = `<formula>${escapeText(exportFormulaText(rule.formula1))}</formula>`;
        const f2 = (rule.operator === 'between' || rule.operator === 'notBetween') && rule.formula2 !== undefined
          ? `<formula>${escapeText(exportFormulaText(rule.formula2))}</formula>`
          : '';
        standardBlocks.push(
          `<conditionalFormatting sqref="${escapeAttribute(sqref)}">` +
          `<cfRule type="cellIs" dxfId="${dxfId}" priority="${rule.priority}" operator="${rule.operator}"${stopAttr}>${f1}${f2}</cfRule>` +
          '</conditionalFormatting>',
        );
        break;
      }
      case 'text': {
        const dxfId = dxfIndexOf(rule.dxf);
        const addr = `${columnLetters(rule.appliesTo[0]?.column ?? 1)}${rule.appliesTo[0]?.row ?? 1}`;
        let attrs = `type="${rule.operator}" dxfId="${dxfId}" priority="${rule.priority}"${stopAttr}`;
        let formulaXml = '';
        if (rule.operator === 'containsText' || rule.operator === 'notContainsText' ||
          rule.operator === 'beginsWith' || rule.operator === 'endsWith') {
          const text = rule.text ?? '';
          const esc = text.replaceAll('"', '""');
          attrs += ` operator="${rule.operator}" text="${escapeAttribute(text)}"`;
          if (rule.operator === 'containsText') formulaXml = `<formula>${escapeText(`ISNUMBER(SEARCH("${esc}",${addr}))`)}</formula>`;
          else if (rule.operator === 'notContainsText') formulaXml = `<formula>${escapeText(`ISERROR(SEARCH("${esc}",${addr}))`)}</formula>`;
          else if (rule.operator === 'beginsWith') formulaXml = `<formula>${escapeText(`LEFT(${addr},${text.length})="${esc}"`)}</formula>`;
          else formulaXml = `<formula>${escapeText(`RIGHT(${addr},${text.length})="${esc}"`)}</formula>`;
        } else if (rule.operator === 'containsBlanks') {
          formulaXml = `<formula>${escapeText(`LEN(TRIM(${addr}))=0`)}</formula>`;
        } else if (rule.operator === 'notContainsBlanks') {
          formulaXml = `<formula>${escapeText(`LEN(TRIM(${addr}))>0`)}</formula>`;
        } else if (rule.operator === 'containsErrors') {
          formulaXml = `<formula>${escapeText(`ISERROR(${addr})`)}</formula>`;
        } else {
          formulaXml = `<formula>${escapeText(`NOT(ISERROR(${addr}))`)}</formula>`;
        }
        standardBlocks.push(
          `<conditionalFormatting sqref="${escapeAttribute(sqref)}"><cfRule ${attrs}>${formulaXml}</cfRule></conditionalFormatting>`,
        );
        break;
      }
      case 'dateOccurring': {
        const dxfId = dxfIndexOf(rule.dxf);
        standardBlocks.push(
          `<conditionalFormatting sqref="${escapeAttribute(sqref)}">` +
          `<cfRule type="timePeriod" dxfId="${dxfId}" priority="${rule.priority}" timePeriod="${rule.timePeriod}"${stopAttr}/>` +
          '</conditionalFormatting>',
        );
        break;
      }
      case 'duplicateUnique': {
        const dxfId = dxfIndexOf(rule.dxf);
        const type = rule.mode === 'unique' ? 'uniqueValues' : 'duplicateValues';
        standardBlocks.push(
          `<conditionalFormatting sqref="${escapeAttribute(sqref)}">` +
          `<cfRule type="${type}" dxfId="${dxfId}" priority="${rule.priority}"${stopAttr}/>` +
          '</conditionalFormatting>',
        );
        break;
      }
      case 'topBottom': {
        const dxfId = dxfIndexOf(rule.dxf);
        standardBlocks.push(
          `<conditionalFormatting sqref="${escapeAttribute(sqref)}">` +
          `<cfRule type="top10" dxfId="${dxfId}" priority="${rule.priority}" rank="${rule.rank}"` +
          `${rule.bottom ? ' bottom="1"' : ''}${rule.percent ? ' percent="1"' : ''}${stopAttr}/>` +
          '</conditionalFormatting>',
        );
        break;
      }
      case 'aboveAverage': {
        const dxfId = dxfIndexOf(rule.dxf);
        standardBlocks.push(
          `<conditionalFormatting sqref="${escapeAttribute(sqref)}">` +
          `<cfRule type="aboveAverage" dxfId="${dxfId}" priority="${rule.priority}"` +
          `${rule.above ? '' : ' aboveAverage="0"'}${rule.equalAverage ? ' equalAverage="1"' : ''}` +
          `${rule.stdDev !== undefined ? ` stdDev="${rule.stdDev}"` : ''}${stopAttr}/>` +
          '</conditionalFormatting>',
        );
        break;
      }
      case 'formula': {
        const dxfId = dxfIndexOf(rule.dxf);
        standardBlocks.push(
          `<conditionalFormatting sqref="${escapeAttribute(sqref)}">` +
          `<cfRule type="expression" dxfId="${dxfId}" priority="${rule.priority}"${stopAttr}>` +
          `<formula>${escapeText(exportFormulaText(rule.formula))}</formula>` +
          '</cfRule></conditionalFormatting>',
        );
        break;
      }
      case 'colorScale': {
        const cfvos = rule.stops.map(s => writeStandardCfvo(s)).join('');
        const colors = rule.stops.map(s => `<color rgb="FF${s.color}"/>`).join('');
        standardBlocks.push(
          `<conditionalFormatting sqref="${escapeAttribute(sqref)}">` +
          `<cfRule type="colorScale" priority="${rule.priority}"><colorScale>${cfvos}${colors}</colorScale></cfRule>` +
          '</conditionalFormatting>',
        );
        break;
      }
      case 'dataBar': {
        const guid = deterministicX14Guid(guidCounter++);
        const showAttr = rule.showValue === false ? ' showValue="0"' : '';
        standardBlocks.push(
          `<conditionalFormatting sqref="${escapeAttribute(sqref)}">` +
          `<cfRule type="dataBar" priority="${rule.priority}">` +
          `<dataBar${showAttr}>${writeStandardCfvo(rule.min)}${writeStandardCfvo(rule.max)}<color rgb="FF${rule.color}"/></dataBar>` +
          `<extLst><ext uri="${cfRuleX14IdExtensionUri}" xmlns:x14="${x14Namespace}"><x14:id>${guid}</x14:id></ext></extLst>` +
          '</cfRule></conditionalFormatting>',
        );
        const sameNegFill = rule.negativeColor !== undefined && rule.negativeColor === rule.color;
        const hasBorder = Boolean(rule.borderColor);
        const sameNegBorder = hasBorder && !rule.negativeBorderColor;
        const axisPos = rule.axisPosition ?? 'automatic';
        const dbAttrs: string[] = [
          `minLength="0"`,
          `maxLength="100"`,
          ...(rule.fillType === 'solid' ? ['gradient="0"'] : []),
          ...(hasBorder ? ['border="1"'] : []),
          ...(sameNegFill ? ['negativeBarColorSameAsPositive="1"'] : []),
          ...(hasBorder && sameNegBorder ? ['negativeBarBorderColorSameAsPositive="1"'] : hasBorder ? ['negativeBarBorderColorSameAsPositive="0"'] : []),
          ...(axisPos !== 'automatic' ? [`axisPosition="${axisPos}"`] : []),
          ...(rule.direction && rule.direction !== 'context' ? [`direction="${rule.direction}"`] : []),
          ...(rule.showValue === false ? ['showValue="0"'] : []),
        ];
        const dbChildren: string[] = [
          writeX14Cfvo(rule.min),
          writeX14Cfvo(rule.max),
          `<x14:fillColor rgb="FF${rule.color}"/>`,
          ...(hasBorder ? [`<x14:borderColor rgb="FF${rule.borderColor}"/>`] : []),
          ...(rule.negativeColor !== undefined && !sameNegFill
            ? [`<x14:negativeFillColor rgb="FF${rule.negativeColor}"/>`]
            : []),
          ...(hasBorder && !sameNegBorder && rule.negativeBorderColor
            ? [`<x14:negativeBorderColor rgb="FF${rule.negativeBorderColor}"/>`]
            : []),
          ...(axisPos !== 'none' && rule.axisColor ? [`<x14:axisColor rgb="FF${rule.axisColor}"/>`] : []),
        ];
        x14Blocks.push(
          `<x14:conditionalFormatting xmlns:xm="${xmNamespace}">` +
          `<x14:cfRule type="dataBar" id="${guid}"><x14:dataBar ${dbAttrs.join(' ')}>${dbChildren.join('')}</x14:dataBar></x14:cfRule>` +
          `<xm:sqref>${escapeText(sqref)}</xm:sqref>` +
          '</x14:conditionalFormatting>',
        );
        break;
      }
      case 'iconSet': {
        const cfvos = ['<cfvo type="percent" val="0"/>', ...rule.thresholds.map(t => writeStandardCfvo({ type: t.type, value: t.value }, t.gte))];
        standardBlocks.push(
          `<conditionalFormatting sqref="${escapeAttribute(sqref)}">` +
          `<cfRule type="iconSet" priority="${rule.priority}">` +
          `<iconSet iconSet="${rule.iconSet}"${rule.reverse ? ' reverse="1"' : ''}${rule.showIconOnly ? ' showValue="0"' : ''}>` +
          cfvos.join('') +
          '</iconSet></cfRule></conditionalFormatting>',
        );
        break;
      }
    }
  }

  const extLstXml = x14Blocks.length > 0
    ? `<extLst><ext uri="${cfX14ExtensionUri}" xmlns:x14="${x14Namespace}"><x14:conditionalFormattings>${x14Blocks.join('')}</x14:conditionalFormattings></ext></extLst>`
    : '';
  return {
    standardXml: standardBlocks.join(''),
    extLstXml,
  };
}
