import { escapeStructuredColumn, parseFormula, type FormulaExpression } from '../../core/formula-references';
import type { WorkbookName } from '../../core/workbook';
import { lastColumn, lastRow } from '../../core/workbook-names';
import { ordinalNameKey } from '../../core/workbook-validation';

const xlwsFunctions = new Set(['FILTER', 'SORT']);

const dynamicArrayFunctions = new Set([
  'FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'SEQUENCE', 'RANDARRAY',
  'VSTACK', 'HSTACK', 'TOROW', 'TOCOL', 'WRAPROWS', 'WRAPCOLS',
  'TAKE', 'DROP', 'CHOOSEROWS', 'CHOOSECOLS', 'EXPAND', 'TEXTSPLIT',
  'XLOOKUP', 'XMATCH', 'LET', 'LAMBDA', 'MAP', 'REDUCE', 'SCAN',
  'BYROW', 'BYCOL', 'MAKEARRAY', 'MMULT', 'TRANSPOSE',
  'MUNIT', 'MINVERSE', 'GROUPBY', 'PIVOTBY', 'TRIMRANGE',
  'LINEST', 'LOGEST', 'TREND', 'GROWTH', 'FREQUENCY', 'MODE.MULT',
]);

const xlfnFunctions = new Set([
  'AGGREGATE', 'ARRAYTOTEXT', 'BYCOL', 'BYROW', 'CEILING.MATH', 'CHOOSECOLS', 'CHOOSEROWS',
  'CONCAT', 'COVARIANCE.S', 'DAYS', 'DROP', 'EXPAND', 'FLOOR.MATH', 'FORECAST.LINEAR',
  'FORMULATEXT', 'HSTACK', 'IFS', 'ISFORMULA', 'ISOMITTED', 'ISOWEEKNUM', 'LAMBDA', 'LET',
  'MAKEARRAY', 'MAP', 'MAXIFS', 'MINIFS', 'MODE.SNGL', 'NETWORKDAYS.INTL', 'NUMBERVALUE',
  'PERCENTILE.EXC', 'PERCENTILE.INC', 'QUARTILE.EXC', 'QUARTILE.INC', 'RANDARRAY', 'RANK.AVG',
  'RANK.EQ', 'REDUCE', 'SCAN', 'SEQUENCE', 'SORTBY', 'STDEV.P', 'STDEV.S', 'SWITCH',
  'TAKE', 'TEXTAFTER', 'TEXTBEFORE', 'TEXTJOIN', 'TEXTSPLIT', 'TOCOL', 'TOROW',
  'UNICHAR', 'UNICODE', 'UNIQUE', 'VALUETOTEXT', 'VAR.P', 'VAR.S', 'VSTACK',
  'WORKDAY.INTL', 'WRAPCOLS', 'WRAPROWS', 'XLOOKUP', 'XMATCH', 'XOR',
  'ACOT', 'ACOTH', 'CSC', 'CSCH', 'SEC', 'SECH', 'COT', 'COTH',
  'CEILING.PRECISE', 'FLOOR.PRECISE', 'COMBINA', 'PERMUTATIONA', 'BASE', 'DECIMAL', 'ARABIC', 'MUNIT',
  'GROUPBY', 'PIVOTBY', 'PERCENTOF', 'TRIMRANGE',
  'BITAND', 'BITOR', 'BITXOR', 'BITLSHIFT', 'BITRSHIFT', 'ERF.PRECISE', 'ERFC.PRECISE',
  'IMCOSH', 'IMCOT', 'IMCSC', 'IMCSCH', 'IMSEC', 'IMSECH', 'IMSINH', 'IMTAN',
  'PDURATION', 'RRI', 'ENCODEURL', 'SHEET', 'SHEETS',
  'REGEXTEST', 'REGEXEXTRACT', 'REGEXREPLACE',
  'BETA.DIST', 'BETA.INV', 'BINOM.DIST', 'BINOM.DIST.RANGE', 'BINOM.INV',
  'CHISQ.DIST', 'CHISQ.DIST.RT', 'CHISQ.INV', 'CHISQ.INV.RT', 'CHISQ.TEST',
  'CONFIDENCE.NORM', 'CONFIDENCE.T', 'COVARIANCE.P',
  'EXPON.DIST', 'F.DIST', 'F.DIST.RT', 'F.INV', 'F.INV.RT', 'F.TEST',
  'FORECAST.ETS', 'FORECAST.ETS.CONFINT', 'FORECAST.ETS.SEASONALITY', 'FORECAST.ETS.STAT',
  'GAMMA', 'GAMMA.DIST', 'GAMMA.INV', 'GAMMALN.PRECISE', 'GAUSS', 'PHI',
  'HYPGEOM.DIST', 'LOGNORM.DIST', 'LOGNORM.INV', 'MODE.MULT', 'NEGBINOM.DIST',
  'NORM.DIST', 'NORM.INV', 'NORM.S.DIST', 'NORM.S.INV',
  'PERCENTRANK.EXC', 'PERCENTRANK.INC', 'POISSON.DIST', 'SKEW.P',
  'T.DIST', 'T.DIST.2T', 'T.DIST.RT', 'T.INV', 'T.INV.2T', 'T.TEST',
  'WEIBULL.DIST', 'Z.TEST',
]);

function transformFormulaIdentifiers(
  source: string,
  mapCallName: (prefix: string, name: string) => string,
  mapBareName?: (name: string) => string,
): string {
  let out = '';
  let i = 0;
  while (i < source.length) {
    const ch = source[i]!;
    if (ch === '"') {
      const start = i++;
      while (i < source.length) {
        if (source[i] === '"' && source[i + 1] === '"') i += 2;
        else if (source[i] === '"') { i++; break; }
        else i++;
      }
      out += source.slice(start, i);
      continue;
    }
    if (ch === "'") {
      const start = i++;
      while (i < source.length) {
        if (source[i] === "'" && source[i + 1] === "'") i += 2;
        else if (source[i] === "'") { i++; break; }
        else i++;
      }
      out += source.slice(start, i);
      continue;
    }
    if (/[\p{L}_]/u.test(ch)) {
      const start = i++;
      while (i < source.length && /[\p{L}\p{N}_.]/u.test(source[i]!)) i++;
      const token = source.slice(start, i);
      let ws = i;
      while (ws < source.length && /\s/.test(source[ws]!)) ws++;
      if (source[ws] === '(') {
        const mapped = mapCallName('', token);
        out += mapped;
      } else {
        out += mapBareName ? mapBareName(token) : token;
      }
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

/** Strips OOXML `_xlfn._xlws.` and `_xlfn.` prefixes outside quoted strings and sheet identifiers. */
export function stripXlfnPrefixes(source: string): string {
  return transformFormulaIdentifiers(
    source,
    (_, token) => token.replace(/^_xlfn\.(?:_xlws\.)?/iu, ''),
    token => /^_xlfn\./iu.test(token) ? token.replace(/^_xlfn\.(?:_xlws\.)?/iu, '') : token,
  );
}

/** Re-applies OOXML `_xlfn.` / `_xlfn._xlws.` prefixes to post-2007 Excel functions on XLSX export. */
export function addXlfnPrefixes(source: string): string {
  return transformFormulaIdentifiers(source, (_, token) => {
    if (/^_xlfn\./iu.test(token)) return token;
    const upper = token.toUpperCase();
    if (xlwsFunctions.has(upper)) return `_xlfn._xlws.${token}`;
    if (xlfnFunctions.has(upper)) return `_xlfn.${token}`;
    return token;
  });
}

function expressionUsesDynamicArray(node: FormulaExpression): boolean {
  switch (node.kind) {
    case 'spill':
      return true;
    case 'call':
      return dynamicArrayFunctions.has(node.name.toUpperCase()) || node.args.some(expressionUsesDynamicArray);
    case 'unary':
      return expressionUsesDynamicArray(node.value);
    case 'invoke':
      return expressionUsesDynamicArray(node.callee) || node.args.some(expressionUsesDynamicArray);
    case 'union':
      return node.parts.some(expressionUsesDynamicArray);
    case 'binary':
      return expressionUsesDynamicArray(node.left) || expressionUsesDynamicArray(node.right);
    default:
      return false;
  }
}

/** Returns true when a formula uses a dynamic-array function or a `#` spill reference. */
export function isDynamicArrayFormula(source: string): boolean {
  try {
    const normalized = source.startsWith('=') ? source : '=' + source;
    return expressionUsesDynamicArray(parseFormula(normalized).expression);
  } catch {
    return false;
  }
}

const simpleStructuredColumnPattern = /^[\p{L}_][\p{L}\p{N}_.]*$/u;

/**
 * Normalizes legacy OOXML `Table[[#This Row],[Col]]` structured references into Excel's
 * modern `[@Col]` / `[@[Col]]` shorthand (omitting the table prefix inside the same table).
 */
export function normalizeStructuredReferencesForImport(
  source: string,
  tables: readonly WorkbookName[],
  sheetId: string,
  row: number,
  column: number,
): string {
  if (!source.includes('#')) return source;
  let parsed: ReturnType<typeof parseFormula>;
  try {
    parsed = parseFormula(source);
  } catch {
    return source;
  }
  if (parsed.structuredReferences.length === 0) return source;

  const enclosingTable = tables.find(
    entry =>
      entry.isTable &&
      !entry.area.invalid &&
      entry.area.sheetId === sheetId &&
      row >= entry.area.row &&
      row <= lastRow(entry.area) &&
      column >= entry.area.column &&
      column <= lastColumn(entry.area),
  );

  const edits: { readonly start: number; readonly end: number; readonly text: string }[] = [];
  for (const ref of parsed.structuredReferences) {
    if (ref.specifiers.length !== 1 || ref.specifiers[0] !== '#This Row') continue;
    const sameTable =
      enclosingTable !== undefined &&
      (ref.table === undefined || ordinalNameKey(ref.table) === ordinalNameKey(enclosingTable.name));
    const tablePrefix = sameTable ? '' : (ref.table ?? '');

    let replacement: string;
    if (ref.startColumn !== undefined && ref.endColumn === undefined) {
      const escaped = escapeStructuredColumn(ref.startColumn);
      replacement = simpleStructuredColumnPattern.test(ref.startColumn)
        ? `${tablePrefix}[@${escaped}]`
        : `${tablePrefix}[@[${escaped}]]`;
    } else if (ref.startColumn !== undefined && ref.endColumn !== undefined) {
      const startEsc = escapeStructuredColumn(ref.startColumn);
      const endEsc = escapeStructuredColumn(ref.endColumn);
      replacement = `${tablePrefix}[@[${startEsc}]:[${endEsc}]]`;
    } else {
      replacement = `${tablePrefix}[@]`;
    }
    edits.push({ start: ref.start, end: ref.end, text: replacement });
  }
  if (edits.length === 0) return source;

  edits.sort((a, b) => b.start - a.start);
  let out = source;
  for (const edit of edits) {
    out = out.slice(0, edit.start) + edit.text + out.slice(edit.end);
  }
  return out;
}

/**
 * Matches Excel 365's open-time upgrade of legacy pre-dynamic-array `<f>` formulas by
 * inserting `@` implicit intersection on scalar-position table column references and
 * multi-cell range references.
 */
export function applyLegacyImplicitIntersection(source: string): string {
  if (!source.includes('[') && !source.includes(':')) return source;
  let parsed: ReturnType<typeof parseFormula>;
  try {
    parsed = parseFormula(source);
  } catch {
    return source;
  }

  const edits: { readonly start: number; readonly end: number; readonly text: string }[] = [];
  const visit = (node: FormulaExpression): void => {
    switch (node.kind) {
      case 'unary':
        if (node.operator === '@') return;
        visit(node.value);
        return;
      case 'binary':
        if (node.operator === ':' || node.operator === ' ') return;
        visit(node.left);
        visit(node.right);
        return;
      case 'structured': {
        const ref = node.reference;
        if (ref.specifiers.length === 0 && ref.startColumn !== undefined && ref.endColumn === undefined) {
          const escaped = escapeStructuredColumn(ref.startColumn);
          const tablePrefix = ref.table ?? '';
          const replacement = simpleStructuredColumnPattern.test(ref.startColumn)
            ? `${tablePrefix}[@${escaped}]`
            : `${tablePrefix}[@[${escaped}]]`;
          edits.push({ start: ref.start, end: ref.end, text: replacement });
        }
        return;
      }
      case 'reference':
        if (node.reference.range) {
          edits.push({ start: node.reference.start, end: node.reference.start, text: '@' });
        }
        return;
      default:
        return;
    }
  };
  visit(parsed.expression);
  if (edits.length === 0) return source;

  edits.sort((a, b) => b.start - a.start);
  let out = source;
  for (const edit of edits) {
    out = out.slice(0, edit.start) + edit.text + out.slice(edit.end);
  }
  return out;
}

/**
 * Serializes shorthand structured references (`[@Col]`, `[@[Unit Price]]`, bare `[Col]`)
 * into OOXML-valid `Table[[#This Row],[Col]]` syntax for XLSX export.
 */
export function serializeStructuredReferencesForExport(
  source: string,
  tables: readonly WorkbookName[],
  sheetId: string,
  row: number,
  column: number,
): string {
  if (!source.includes('[')) return source;
  const hasEq = source.startsWith('=');
  const normalized = hasEq ? source : '=' + source;
  let parsed: ReturnType<typeof parseFormula>;
  try {
    parsed = parseFormula(normalized);
  } catch {
    return source;
  }
  if (parsed.structuredReferences.length === 0) return source;

  const enclosingTable = tables.find(
    entry =>
      entry.isTable &&
      !entry.area.invalid &&
      entry.area.sheetId === sheetId &&
      row >= entry.area.row &&
      row <= lastRow(entry.area) &&
      column >= entry.area.column &&
      column <= lastColumn(entry.area),
  );

  const edits: { readonly start: number; readonly end: number; readonly text: string }[] = [];
  for (const ref of parsed.structuredReferences) {
    if (!ref.specifiers.includes('@') && ref.table !== undefined) continue;
    const tableName = ref.table ?? enclosingTable?.name ?? '';
    const specs = ref.specifiers.map(s => (s === '@' ? '#This Row' : s));
    const items = specs.map(s => `[${s}]`);
    if (ref.startColumn !== undefined && ref.endColumn !== undefined) {
      items.push(`[${escapeStructuredColumn(ref.startColumn)}]:[${escapeStructuredColumn(ref.endColumn)}]`);
    } else if (ref.startColumn !== undefined) {
      items.push(`[${escapeStructuredColumn(ref.startColumn)}]`);
    }
    const replacement =
      items.length === 1 && ref.endColumn === undefined
        ? `${tableName}${items[0]}`
        : `${tableName}[${items.join(',')}]`;
    const offset = hasEq ? 0 : 1;
    edits.push({ start: ref.start - offset, end: ref.end - offset, text: replacement });
  }
  if (edits.length === 0) return source;

  edits.sort((a, b) => b.start - a.start);
  let out = source;
  for (const edit of edits) {
    out = out.slice(0, edit.start) + edit.text + out.slice(edit.end);
  }
  return out;
}
