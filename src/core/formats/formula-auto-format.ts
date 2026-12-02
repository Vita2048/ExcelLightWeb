import { parseFormula, type FormulaExpression } from '../formula-references';
import { resolvedCellStyle, type DocumentId, type SheetDocument, type WorkbookDocument } from '../workbook';
import { ordinalNameKey } from '../workbook-validation';
import { formatLocale } from './format-locales';
import { currencyFormat, formatName } from './number-catalog';

type InferredKind = 'date' | 'datetime' | 'time' | 'currency' | 'percentage' | 'explicit';

interface InferredFormat {
  readonly kind: InferredKind;
  readonly code?: string;
}

const dateFunctions = new Set(['TODAY', 'DATE', 'DATEVALUE', 'EDATE', 'EOMONTH', 'WORKDAY', 'WORKDAY.INTL']);
const timeFunctions = new Set(['TIME', 'TIMEVALUE']);
const currencyFunctions = new Set(['PMT', 'PV', 'FV', 'NPV', 'XNPV', 'IPMT', 'PPMT', 'SLN', 'DB', 'DDB']);
const percentageFunctions = new Set(['IRR', 'XIRR', 'RATE']);

function isTemporal(kind: InferredKind): boolean {
  return kind === 'date' || kind === 'datetime' || kind === 'time';
}

function findTargetSheet(document: WorkbookDocument, defaultSheetId: DocumentId, name?: string): SheetDocument | undefined {
  if (name === undefined) return document.sheets.find(s => s.id === defaultSheetId);
  const targetKey = ordinalNameKey(name);
  return document.sheets.find(s => ordinalNameKey(s.name) === targetKey);
}

function classifyFormat(code: string): InferredFormat | undefined {
  if (!code || /^general$/iu.test(code) || code === '@') return undefined;
  switch (formatName(code)) {
    case 'Short Date':
    case 'Long Date':
      return { kind: 'date', code };
    case 'Time':
      return { kind: 'time', code };
    case 'Currency':
    case 'Accounting':
      return { kind: 'currency', code };
    case 'Percentage':
      return { kind: 'percentage', code };
    default:
      return { kind: 'explicit', code };
  }
}

function isTemporalReference(
  expr: FormulaExpression,
  document: WorkbookDocument,
  sheetId: DocumentId,
): boolean {
  if (expr.kind !== 'reference') return false;
  const ref = expr.reference;
  if (ref.range || ref.endSheet !== undefined || ref.first.row === undefined || ref.first.column === undefined) {
    return false;
  }
  const targetSheet = findTargetSheet(document, sheetId, ref.sheet);
  if (!targetSheet) return false;
  const refFormat = resolvedCellStyle(targetSheet, { row: ref.first.row, column: ref.first.column })?.numberFormat;
  const classified = refFormat ? classifyFormat(refFormat) : undefined;
  return classified ? isTemporal(classified.kind) : false;
}

function firstBranchFormat(
  branches: readonly FormulaExpression[],
  document: WorkbookDocument,
  sheetId: DocumentId,
  depth: number,
): InferredFormat | undefined {
  for (const branch of branches) {
    const inferred = inferExpressionFormat(branch, document, sheetId, depth + 1);
    if (inferred) return inferred;
  }
  return undefined;
}

function inferExpressionFormat(
  expr: FormulaExpression,
  document: WorkbookDocument,
  sheetId: DocumentId,
  depth: number,
): InferredFormat | undefined {
  if (depth > 16) return undefined;
  switch (expr.kind) {
    case 'call': {
      const upper = expr.name.toUpperCase();
      const name = upper.startsWith('_XLFN.') ? upper.slice(6) : upper;
      if (dateFunctions.has(name)) return { kind: 'date' };
      if (name === 'NOW') return { kind: 'datetime' };
      if (timeFunctions.has(name)) return { kind: 'time' };
      if (currencyFunctions.has(name)) return { kind: 'currency' };
      if (percentageFunctions.has(name)) return { kind: 'percentage' };
      if (name === 'IF') {
        return firstBranchFormat(expr.args.slice(1, 3), document, sheetId, depth);
      }
      if (name === 'IFERROR' || name === 'IFNA') {
        return firstBranchFormat(expr.args.slice(0, 2), document, sheetId, depth);
      }
      if (name === 'IFS') {
        const branches = expr.args.filter((_, index) => index % 2 === 1);
        return firstBranchFormat(branches, document, sheetId, depth);
      }
      if (name === 'SWITCH') {
        const branches: FormulaExpression[] = [];
        for (let i = 2; i < expr.args.length; i += 2) {
          branches.push(expr.args[i]!);
        }
        if (expr.args.length >= 2 && expr.args.length % 2 === 0) {
          branches.push(expr.args[expr.args.length - 1]!);
        }
        return firstBranchFormat(branches, document, sheetId, depth);
      }
      if (name === 'CHOOSE') {
        return firstBranchFormat(expr.args.slice(1), document, sheetId, depth);
      }
      return undefined;
    }
    case 'unary': {
      if (expr.operator !== '+' && expr.operator !== '-') return undefined;
      const inner = inferExpressionFormat(expr.value, document, sheetId, depth + 1);
      if (!inner || isTemporal(inner.kind)) return undefined;
      return inner;
    }
    case 'binary': {
      if (expr.operator !== '+' && expr.operator !== '-') return undefined;
      const left = inferExpressionFormat(expr.left, document, sheetId, depth + 1);
      const right = inferExpressionFormat(expr.right, document, sheetId, depth + 1);
      if (left && isTemporal(left.kind)) {
        if ((right && isTemporal(right.kind)) || (expr.operator === '-' && isTemporalReference(expr.right, document, sheetId))) {
          return undefined;
        }
        return left;
      }
      if (expr.operator === '+' && right && isTemporal(right.kind)) {
        return right;
      }
      if (left?.kind === 'currency') return left;
      if (right?.kind === 'currency') return right;
      return undefined;
    }
    default:
      return undefined;
  }
}

const regionCurrencies = {
  'cs-CZ': 'CZK',
  'en-GB': 'GBP',
  'sk-SK': 'EUR-SK',
  'pl-PL': 'PLN',
  'de-DE': 'EUR',
  'fr-FR': 'EUR',
} as const;

function defaultCurrencyCode(localeTag: string): string {
  const currency = Object.hasOwn(regionCurrencies, localeTag)
    ? regionCurrencies[localeTag as keyof typeof regionCurrencies]
    : 'USD';
  return currencyFormat(currency, 2);
}

/**
 * Infers an automatic Excel number format when a formula with an intrinsic result format
 * (date/time/currency/percentage or single-cell reference propagation) is entered into a General cell.
 */
export function inferFormulaNumberFormat(
  document: WorkbookDocument,
  sheetId: DocumentId,
  source: string,
  locale?: string,
): string | undefined {
  let expression: FormulaExpression;
  try {
    expression = parseFormula(source).expression;
  } catch {
    return undefined;
  }
  const inferred = inferExpressionFormat(expression, document, sheetId, 0);
  if (!inferred) return undefined;
  if (inferred.code) return inferred.code;
  const loc = formatLocale(locale);
  switch (inferred.kind) {
    case 'date':
      return loc.shortDate;
    case 'datetime':
      return `${loc.shortDate} h:mm`;
    case 'time':
      return loc.longTime;
    case 'currency':
      return defaultCurrencyCode(loc.tag);
    case 'percentage':
      return '0.00%';
    case 'explicit':
      return undefined;
  }
}
