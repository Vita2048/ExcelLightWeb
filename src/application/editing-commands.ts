import { isDimensionEmpty } from '../core/outline';
import {
  assertNoCseOverlap,
  assertNoPartialCseOverlap,
  CSE_PARTIAL_EDIT_MESSAGE,
  cseExtentOf,
  extentsOverlap,
  isMultiCellCseAnchor,
} from '../core/cse-arrays';
import { isDataTableAnchor, isDataTableSource } from '../core/what-if';
import { assertSheetPermission, assertSheetUnlockedForEdit } from '../core/protection';
import {
  extentContainsCoord,
  sortComments,
  type CellComment,
} from '../core/comment';
import {
  sortHyperlinks,
  type CellHyperlink,
} from '../core/hyperlink';
import {
  boxToExtent, conditionalFormatLimits, intersectExtent, normalizeRulePriorities,
  rewriteConditionalFormatFormulas, subtractExtent, subtractExtents, type ConditionalFormatRule,
} from '../core/conditional-format';
import {
  clearDataValidationsInExtents, dataValidationLimits, rewriteDataValidationRuleFormulas,
  type DataValidationRule,
} from '../core/data-validation';
import {
  extentContainsPoint,
  removeSparklinesInExtents,
  rewriteSparklineFormula,
  rewriteSparklineGroupFormulas,
  type SparklineGroup,
  type SparklineItem,
} from '../core/sparkline';
import {
  normalizeCellTextRuns,
  propagateCellFontStyleToRuns,
  type CellTextRun,
} from '../core/rich-text';
import { cellKey, defaultPythonSource, documentLimits as limits, findCell, findColumnStyle, findRowStyle, ownDto, resolvedCellStyle, worksheetViewport,
  type AxisDimension, type CellContent, type CellDocument, type CellExtent, type CellReference, type CellStyle, type Coordinate, type PythonBlock, type SheetDocument,
} from '../core/workbook';
import { equalDto } from '../core/workbook-delta';
import { parseTemporalEntry, parseTemporalWithFormat, temporalEntry } from '../core/formats/temporal';
import type { NumberSeparators } from '../core/formats/cell-format';
import { requireDocument } from '../core/workbook-validation';
import {
  copyReferences, formulaAddress, intersection, moveReferences, qualifyStructuredReferences, quoteSheet,
  type ReferenceBox, type ReferenceMove,
} from '../core/formula-references';
import { effectiveCellStyle } from '../core/table-style';
import { tableAt, tablesOnSheet } from '../core/workbook-names';
import { transformPythonBlock } from '../python/references';
import { unlockedRangesForSheet, type WorkbookSnapshot } from './workbook-protocol';
import type { CellEdit, SetCellsCommand, WorkbookCommand } from './workbook-session';

export type PasteMode =
  | 'all'
  | 'formulas'
  | 'values'
  | 'formats'
  | 'comments'
  | 'validation'
  | 'allExceptBorders'
  | 'columnWidths'
  | 'formulasAndNumberFormats'
  | 'valuesAndNumberFormats'
  | 'valuesAndSourceFormatting'
  | 'link';
export type PasteOperation = 'none' | 'add' | 'subtract' | 'multiply' | 'divide';
export interface PasteSpecialOptions {
  readonly mode: PasteMode;
  readonly operation?: PasteOperation;
  readonly skipBlanks?: boolean;
  readonly transpose?: boolean;
}
export type ClearMode = 'all' | 'contents' | 'formats' | 'comments' | 'hyperlinks';
export type FillDirection = 'down' | 'right' | 'up' | 'left';
export type Aggregate = 'SUM' | 'AVERAGE' | 'COUNT' | 'MAX' | 'MIN';
export interface EditRange extends CellExtent { readonly sheetId: string }
export interface ClipboardBlock {
  readonly sessionId: string;
  readonly authoredRevision: number;
  readonly range: EditRange;
  readonly cells: readonly (CellDocument | null)[];
  readonly styles?: readonly (CellStyle | null)[];
  readonly merges: readonly CellExtent[];
  readonly columnWidths?: readonly (number | undefined)[];
  readonly comments?: readonly CellComment[];
  readonly hyperlinks?: readonly CellHyperlink[];
  readonly cut: boolean;
  readonly external?: boolean;
}
export const clipboardTextLimit = 4 * 1024 * 1024;
const blank = Object.freeze({ kind: 'blank' } as const);
const numberPattern = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu;

export function isPythonEntry(text: string): boolean {
  return /^=PY(?:\(\))?$/iu.test(text.trim());
}

function pythonContent(makeId: () => string): CellContent {
  const block: PythonBlock = { id: makeId(), source: defaultPythonSource, bindings: [], lastValue: null,
    hasResult: false, inputFingerprint: null, runtimeFingerprint: null, status: 'never', error: null,
    lastTable: null, spillActive: false, lastFigure: null, placements: [] };
  return { kind: 'python', blockId: block.id, source: block.source, block };
}

export function parseLocalizedNumber(trimmed: string, separators: NumberSeparators): number | undefined {
  if (!trimmed) return undefined;
  let body = trimmed;
  let sign = '';
  if (body[0] === '+' || body[0] === '-') {
    sign = body[0]!;
    body = body.slice(1);
  }
  if (!body) return undefined;
  let exp = '';
  const expMatch = /[eE]([+-]?\d+)$/u.exec(body);
  if (expMatch) {
    exp = 'e' + expMatch[1]!;
    body = body.slice(0, expMatch.index);
  }
  const dec = separators.decimal;
  const grp = separators.group;
  let intPart = body;
  let fracPart = '';
  let hasDecimal = false;
  if (dec) {
    const decIdx = body.indexOf(dec);
    if (decIdx >= 0) {
      if (body.indexOf(dec, decIdx + dec.length) >= 0) return undefined;
      intPart = body.slice(0, decIdx);
      fracPart = body.slice(decIdx + dec.length);
      hasDecimal = true;
    }
  }
  if (grp) {
    const spaceLikeGroup = grp === ' ' || grp === '\u00a0' || grp === '\u202f';
    const normalizedInt = spaceLikeGroup ? intPart.replace(/[ \u00a0\u202f]/gu, grp) : intPart;
    if (normalizedInt.includes(grp)) {
      const escapedGrp = grp.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
      const groupedPattern = new RegExp(`^\\d{1,3}(?:${escapedGrp}\\d{3})+$`, 'u');
      if (!groupedPattern.test(normalizedInt)) return undefined;
      intPart = normalizedInt.split(grp).join('');
    }
  }
  if (intPart && !/^\d+$/u.test(intPart)) return undefined;
  if (fracPart && !/^\d+$/u.test(fracPart)) return undefined;
  if (!intPart && !fracPart) return undefined;
  const canonical = `${sign}${intPart || '0'}${hasDecimal && fracPart ? '.' + fracPart : ''}${exp}`;
  const value = Number(canonical);
  return Number.isFinite(value) ? value : undefined;
}

function parseNumericBodyFlexible(
  body: string,
  numberSeparators?: NumberSeparators,
): { readonly value: number; readonly hasDecimals: boolean } | undefined {
  const cleaned = body.trim();
  if (!cleaned) return undefined;

  if (numberSeparators) {
    const localized = parseLocalizedNumber(cleaned, numberSeparators);
    if (localized !== undefined) {
      return {
        value: localized,
        hasDecimals: Boolean(numberSeparators.decimal && cleaned.includes(numberSeparators.decimal)),
      };
    }
  }

  // Space/NBSP thousands grouping with comma decimal (e.g. "1 036,00")
  if (/[ \u00a0\u202f]/u.test(cleaned)) {
    const normalized = cleaned.replace(/[ \u00a0\u202f]/gu, ' ');
    if (normalized.includes(',')) {
      const val = parseLocalizedNumber(normalized, { decimal: ',', group: ' ' });
      if (val !== undefined) return { value: val, hasDecimals: true };
    }
    if (normalized.includes('.')) {
      const val = parseLocalizedNumber(normalized, { decimal: '.', group: ' ' });
      if (val !== undefined) return { value: val, hasDecimals: true };
    }
    const val = parseLocalizedNumber(normalized, { decimal: '', group: ' ' });
    if (val !== undefined) return { value: val, hasDecimals: false };
  }

  const lastDot = cleaned.lastIndexOf('.');
  const lastComma = cleaned.lastIndexOf(',');
  if (lastDot >= 0 && lastComma >= 0) {
    if (lastComma > lastDot) {
      const val = parseLocalizedNumber(cleaned, { decimal: ',', group: '.' });
      if (val !== undefined) return { value: val, hasDecimals: true };
    } else {
      const val = parseLocalizedNumber(cleaned, { decimal: '.', group: ',' });
      if (val !== undefined) return { value: val, hasDecimals: true };
    }
  } else if (lastComma >= 0) {
    const after = cleaned.slice(lastComma + 1);
    const commaCount = cleaned.split(',').length - 1;
    if (commaCount === 1 && /^\d{1,2}$/u.test(after)) {
      const val = parseLocalizedNumber(cleaned, { decimal: ',', group: '' });
      if (val !== undefined) return { value: val, hasDecimals: true };
    }
    const grouped = parseLocalizedNumber(cleaned, { decimal: '.', group: ',' });
    if (grouped !== undefined) return { value: grouped, hasDecimals: false };
  }

  if (numberPattern.test(cleaned) && Number.isFinite(Number(cleaned))) {
    return { value: Number(cleaned), hasDecimals: cleaned.includes('.') };
  }
  return undefined;
}

const leadingCurrencyRe = /^([+\-]?)\s*([$€£])\s*([+\-]?)\s*(.+)$/u;
const trailingCurrencyRe = /^([+\-]?)\s*(.+?)\s*(Kč|zł|[$€£])$/iu;

function currencyFormatFor(symbol: string, hasDecimals: boolean): string {
  switch (symbol.toLowerCase()) {
    case '$': return hasDecimals ? '$#,##0.00' : '$#,##0';
    case '€': return hasDecimals ? '#,##0.00 "€"' : '#,##0 "€"';
    case '£': return hasDecimals ? '"£"#,##0.00' : '"£"#,##0';
    case 'kč': return hasDecimals ? '#,##0.00 "Kč"' : '#,##0 "Kč"';
    case 'zł': return hasDecimals ? '#,##0.00 "zł"' : '#,##0 "zł"';
    default: return hasDecimals ? '#,##0.00' : '#,##0';
  }
}

export function parseFormattedNumericEntry(
  rawTrimmed: string,
  numberSeparators?: NumberSeparators,
): { readonly value: number; readonly inferredFormat?: string } | undefined {
  if (!rawTrimmed || rawTrimmed.startsWith('=')) return undefined;

  let negative = false;
  let core = rawTrimmed;
  if (core.startsWith('(') && core.endsWith(')') && core.length > 2) {
    negative = true;
    core = core.slice(1, -1).trim();
  }

  // Percentage: e.g. "15%", "0%", "12,5%", "-1 234,5%"
  if (core.endsWith('%')) {
    let body = core.slice(0, -1).trim();
    if (body.startsWith('-')) { negative = !negative; body = body.slice(1).trim(); }
    else if (body.startsWith('+')) { body = body.slice(1).trim(); }
    const parsed = parseNumericBodyFlexible(body, numberSeparators);
    if (!parsed) return undefined;
    const value = (negative ? -parsed.value : parsed.value) / 100;
    if (!Number.isFinite(value)) return undefined;
    return { value, inferredFormat: parsed.hasDecimals ? '0.00%' : '0%' };
  }

  // Leading currency symbol: "$64,00", "-$1,036.00", "$-64.00", "£50", "€12,50"
  const lead = leadingCurrencyRe.exec(core);
  if (lead) {
    if (lead[1] === '-') negative = !negative;
    if (lead[3] === '-') negative = !negative;
    const symbol = lead[2]!;
    const parsed = parseNumericBodyFlexible(lead[4]!, numberSeparators);
    if (parsed) {
      const value = negative ? -parsed.value : parsed.value;
      if (Number.isFinite(value)) {
        return { value, inferredFormat: currencyFormatFor(symbol, parsed.hasDecimals) };
      }
    }
  }

  // Trailing currency symbol: "1 234,50 Kč", "64,00 €", "-50 zł"
  const trail = trailingCurrencyRe.exec(core);
  if (trail) {
    if (trail[1] === '-') negative = !negative;
    let numText = trail[2]!.trim();
    if (numText.startsWith('-')) { negative = !negative; numText = numText.slice(1).trim(); }
    else if (numText.startsWith('+')) { numText = numText.slice(1).trim(); }
    const symbol = trail[3]!;
    const parsed = parseNumericBodyFlexible(numText, numberSeparators);
    if (parsed) {
      const value = negative ? -parsed.value : parsed.value;
      if (Number.isFinite(value)) {
        return { value, inferredFormat: currencyFormatFor(symbol, parsed.hasDecimals) };
      }
    }
  }

  // Parenthesized negative number: "(5)" -> -5, "(1,234)" -> -1234. Reject "(-5)" / "(+5)".
  if (negative && core && core[0] !== '+' && core[0] !== '-') {
    const seps = numberSeparators ?? { decimal: '.', group: ',' };
    const parsed = parseLocalizedNumber(core, seps);
    if (parsed !== undefined && Number.isFinite(parsed)) {
      const spaceLikeGroup = seps.group === ' ' || seps.group === '\u00a0' || seps.group === '\u202f';
      const hasGrouping = Boolean(
        seps.group && (spaceLikeGroup ? /[ \u00a0\u202f]/u.test(core) : core.includes(seps.group)),
      );
      const hasDecimals = Boolean(seps.decimal && core.includes(seps.decimal));
      return {
        value: -parsed,
        ...(hasGrouping ? { inferredFormat: hasDecimals ? '#,##0.00' : '#,##0' } : {}),
      };
    }
  }

  return undefined;
}

export function isQuotePrefixedEntry(text: string, style?: CellStyle): boolean {
  return style?.numberFormat !== '@' && text.startsWith("'");
}

export function inferEntryNumberFormat(
  text: string,
  style?: CellStyle,
  numberSeparators?: NumberSeparators,
  locale?: string,
): string | undefined {
  if (style?.numberFormat && !/^general$/iu.test(style.numberFormat)) return undefined;
  const trimmed = text.trim();
  const formatted = parseFormattedNumericEntry(trimmed, numberSeparators);
  if (formatted) return formatted.inferredFormat;
  const temporal = parseTemporalWithFormat(trimmed, style?.numberFormat, locale);
  if (temporal) return temporal.inferredFormat;
  return undefined;
}

/** Parse typed text. Python entry needs identity creation; an existing anchor keeps its block. */
export function parseEntry(text: string, style?: CellStyle, locale?: string,
  options?: {
    readonly makeId: () => string;
    readonly existing?: CellContent | undefined;
    readonly autoDecimalPlaces?: number | undefined;
    readonly numberSeparators?: NumberSeparators | undefined;
    readonly allowCanonicalDot?: boolean | undefined;
  }): CellContent {
  if (text === '') return blank;
  if (style?.numberFormat === '@') return { kind: 'text', value: text };
  if (text.startsWith("'")) return { kind: 'text', value: text.slice(1) };
  if (isPythonEntry(text)) {
    if (options?.existing?.kind === 'python') return options.existing;
    requireDocument(options?.makeId, 'Python entry needs a workbook identity factory.');
    return pythonContent(options.makeId);
  }
  if (text.startsWith('=')) {
    requireDocument(!isDataTableSource(text), "Function isn't valid. Use Data → What-If Analysis → Data Table to create a data table.");
    return { kind: 'formula', source: text };
  }
  const trimmed = text.trim();
  const autoPlaces = options?.autoDecimalPlaces;
  if (
    autoPlaces !== undefined && Number.isInteger(autoPlaces) && autoPlaces !== 0 &&
    autoPlaces >= -300 && autoPlaces <= 300 && /^[+-]?\d+$/u.test(trimmed)
  ) {
    const scaled = Number(`${trimmed}e${-autoPlaces}`);
    if (Number.isFinite(scaled)) return { kind: 'number', value: scaled };
  }
  const seps = options?.numberSeparators;
  if (seps) {
    const localized = parseLocalizedNumber(trimmed, seps);
    if (localized !== undefined) return { kind: 'number', value: localized };
  }
  if ((!seps || seps.decimal === '.' || (options?.allowCanonicalDot && seps.group !== '.')) && numberPattern.test(trimmed) && Number.isFinite(Number(trimmed))) {
    return { kind: 'number', value: Number(trimmed) };
  }
  const formattedNumeric = parseFormattedNumericEntry(trimmed, seps);
  if (formattedNumeric) return { kind: 'number', value: formattedNumeric.value };
  const serial = parseTemporalEntry(trimmed, style?.numberFormat, locale);
  if (serial !== undefined) return { kind: 'number', value: serial };
  if (/^(?:true|false)$/iu.test(trimmed)) return { kind: 'boolean', value: trimmed.toLowerCase() === 'true' };
  return { kind: 'text', value: text };
}

export type SelectionSpanKind = 'cells' | 'rows' | 'columns' | 'sheet';

export function rangeSpanKind(range: CellExtent): SelectionSpanKind {
  const allRows = range.row === 1 && range.rows === limits.rows;
  const allColumns = range.column === 1 && range.columns === limits.columns;
  return allRows && allColumns ? 'sheet' : allRows ? 'columns' : allColumns ? 'rows' : 'cells';
}

export function editorEntryText(
  cell: CellDocument | undefined,
  locale?: string,
  style: CellStyle | undefined = cell?.style,
  numberSeparators?: NumberSeparators,
): string {
  if (cell?.content.kind === 'number') {
    const temporal = temporalEntry(cell.content.value, style?.numberFormat, locale);
    if (temporal !== undefined) return temporal;
    const raw = entryText(cell);
    return numberSeparators && numberSeparators.decimal !== '.'
      ? raw.replace('.', numberSeparators.decimal)
      : raw;
  }
  if (cell?.content.kind === 'text' && style?.quotePrefix) {
    return "'" + cell.content.value;
  }
  return entryText(cell);
}

export function entryText(cell: CellDocument | undefined): string {
  switch (cell?.content.kind) {
    case 'number':
    case 'boolean': return String(cell.content.value);
    case 'text': return cell.content.value;
    case 'formula': return cell.content.source;
    case 'python': return '=PY()';
    default: return '';
  }
}

function box(range: CellExtent): ReferenceBox {
  return { top: range.row, left: range.column, bottom: range.row + range.rows - 1, right: range.column + range.columns - 1 };
}
function extent({ top, left, bottom, right }: ReferenceBox): CellExtent {
  return { row: top, column: left, rows: bottom - top + 1, columns: right - left + 1 };
}
function includes(range: ReferenceBox, point: Coordinate): boolean {
  return point.row >= range.top && point.row <= range.bottom && point.column >= range.left && point.column <= range.right;
}
function contains(a: ReferenceBox, b: ReferenceBox): boolean {
  return includes(a, { row: b.top, column: b.left }) && includes(a, { row: b.bottom, column: b.right });
}
export function checkedSheet(basis: WorkbookSnapshot, range: EditRange): SheetDocument {
  const sheet = basis.document.sheets.find(sheet => sheet.id === range.sheetId);
  const { top, left, bottom, right } = box(range);
  requireDocument(sheet && [range.row, range.column, range.rows, range.columns].every(Number.isSafeInteger) &&
    top >= 1 && left >= 1 && range.rows >= 1 && range.columns >= 1 && bottom <= limits.rows && right <= limits.columns,
  'Selection is outside the worksheet.');
  return sheet;
}
function point(sheetId: string, row: number, column: number): CellReference { return { sheetId, row, column }; }
function command(label: string, edits: readonly CellEdit[]): SetCellsCommand { return { kind: 'set-cells', edits, label }; }

export function expandMerges(range: EditRange, sheet: SheetDocument): EditRange {
  let expanded = box(range);
  for (;;) {
    const previous = expanded;
    for (const merge of sheet.merges) {
      const area = box(merge);
      if (!intersection(expanded, area) || contains(expanded, area)) continue;
      expanded = { top: Math.min(expanded.top, area.top), left: Math.min(expanded.left, area.left),
        bottom: Math.max(expanded.bottom, area.bottom), right: Math.max(expanded.right, area.right) };
    }
    if (previous === expanded) return { sheetId: range.sheetId, ...extent(expanded) };
  }
}

export function captureClipboard(basis: WorkbookSnapshot, selection: EditRange, cut: boolean): ClipboardBlock {
  const sheet = checkedSheet(basis, selection);
  const range = expandMerges(selection, sheet);
  requireDocument(range.rows * range.columns <= limits.cells, 'Clipboard selection is too large.');
  const sheetTables = tablesOnSheet(basis.document, sheet.id);
  const cells: (CellDocument | null)[] = [];
  const styles: (CellStyle | null)[] = [];
  for (let row = range.row; row < range.row + range.rows; row++) {
    for (let column = range.column; column < range.column + range.columns; column++) {
      const cell = findCell(sheet, { row, column });
      const isPythonSpill = (Boolean(cell?.spillOwner) && cell?.spillKind !== 'formula' && cell?.spillKind !== 'pivot')
        || (cell?.content.kind === 'python' && Boolean(cell.content.block?.spillActive));
      requireDocument(!isPythonSpill, 'Copy or move the complete Python spill.');
      cells.push(cell ?? null);
      const resolved = resolvedCellStyle(sheet, { row, column }, cell);
      const effective = effectiveCellStyle(resolved, { row, column }, sheetTables, basis.document.theme, basis.document.customTableStyles);
      styles.push(effective ?? null);
    }
  }
  if (cut) {
    assertNoPartialCseOverlap(sheet, [range]);
    const capturedIds = new Set(cells.filter((c): c is CellDocument => c !== null).map(c => c.id));
    for (const cell of cells) {
      if (!cell) continue;
      requireDocument(cell.spillKind !== 'pivot', 'Cannot cut part of a PivotTable.');
      requireDocument(!(cell.spillKind === 'formula' && (!cell.spillOwner || !capturedIds.has(cell.spillOwner))),
        'Cannot cut part of a spilled range.');
    }
  }
  const comments = sheet.comments?.filter(comment => extentContainsCoord(range, comment)) ?? [];
  const hyperlinks = sheet.hyperlinks?.filter(link => extentContainsCoord(range, link)) ?? [];
  const columnWidths = Array.from({ length: range.columns }, (_, idx) => {
    const colIndex = range.column + idx;
    return sheet.columns.find(col => col.index === colIndex)?.size ?? sheet.defaultColumnWidth;
  });
  return ownDto({ sessionId: basis.sessionId, authoredRevision: basis.authoredRevision, range, cells, cut,
    merges: sheet.merges.filter(merge => intersection(box(merge), box(range))),
    ...(styles.some(style => style !== null) && { styles }),
    ...(columnWidths.some(width => width !== undefined) && { columnWidths }),
    ...(comments.length > 0 && { comments }),
    ...(hyperlinks.length > 0 && { hyperlinks }),
  });
}

export function clipboardText(block: ClipboardBlock): string {
  const rows: string[] = [];
  let length = 0;
  for (let row = 0; row < block.range.rows; row++) {
    const fields = block.cells.slice(row * block.range.columns, (row + 1) * block.range.columns).map(cell => {
      if (cell?.spillKind === 'formula' && cell.content.kind === 'blank' && cell.cache) {
        const cached = cell.cache;
        const text = String(cached.value);
        return cached.kind === 'text' || /[\t\r\n"]/u.test(text) ? '"' + text.replaceAll('"', '""') + '"' : text;
      }
      const text = entryText(cell ?? undefined);
      return cell?.content.kind === 'text' || /[\t\r\n"]/u.test(text) ? '"' + text.replaceAll('"', '""') + '"' : text;
    });
    const text = fields.join('\t');
    length += text.length + (row === 0 ? 0 : 2);
    requireDocument(length <= clipboardTextLimit, 'Clipboard text exceeds 4 MiB.');
    rows.push(text);
  }
  return rows.join('\r\n');
}

interface Field { text: string; quoted: boolean }

function parseTsv(text: string): Field[][] {
  requireDocument(text.length <= clipboardTextLimit && !text.includes('\0'), 'Clipboard text is invalid or exceeds 4 MiB.');
  const rows: Field[][] = [];
  let row: Field[] = [];
  let value = '';
  let quoted = false;
  let state: 'start' | 'quoted' | 'closed' | 'plain' = 'start';
  function addCell() {
    row.push({ text: value, quoted });
    requireDocument(row.length <= limits.columns, 'Clipboard has too many columns.');
    value = ''; quoted = false; state = 'start';
  }
  function addRow() {
    addCell();
    requireDocument(rows.length < limits.rows && (!rows.length || rows[0]!.length === row.length) &&
      (rows.length + 1) * row.length <= limits.cells, 'Clipboard must be a bounded rectangle.');
    rows.push(row);
    row = [];
  }
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (state === 'quoted') {
      if (ch === '"' && text[i + 1] === '"') { value += '"'; i++; }
      else if (ch === '"') state = 'closed';
      else value += ch;
    } else if (state === 'start' && ch === '"') {
      quoted = true; state = 'quoted';
    } else if (ch === '\t') {
      addCell();
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      addRow();
    } else {
      requireDocument(state !== 'closed', 'Unexpected characters after quoted clipboard field.');
      value += ch;
      state = 'plain';
    }
  }
  requireDocument(state !== 'quoted', 'Unclosed quoted clipboard field.');
  if (row.length || value.length || quoted || !rows.length) addRow();
  return rows;
}

function destination(basis: WorkbookSnapshot, target: EditRange, rows: number, columns: number, cut = false) {
  const sheet = checkedSheet(basis, target);
  const scalarInMerge = rows === 1 && columns === 1 && sheet.merges.some(merge =>
    merge.row === target.row && merge.column === target.column &&
    (target.rows === 1 && target.columns === 1 || target.rows === merge.rows && target.columns === merge.columns));
  const singleTarget = scalarInMerge || (target.rows === 1 && target.columns === 1);
  const exactMatch = target.rows === rows && target.columns === columns;
  const tiledMatch = !cut && target.rows % rows === 0 && target.columns % columns === 0;
  requireDocument(singleTarget || exactMatch || tiledMatch,
    'Paste selection must match clipboard dimensions, be an exact multiple for copy, or be one cell.');
  const range = singleTarget ? { ...target, rows, columns } : target;
  checkedSheet(basis, range);
  return {
    sheet,
    range,
    scalarInMerge,
    tileRows: range.rows / rows,
    tileColumns: range.columns / columns,
  };
}

function normalizePasteOptions(input: PasteMode | PasteSpecialOptions): {
  readonly mode: PasteMode;
  readonly operation: PasteOperation;
  readonly skipBlanks: boolean;
  readonly transpose: boolean;
} {
  if (typeof input === 'string') {
    return { mode: input, operation: 'none', skipBlanks: false, transpose: false };
  }
  return {
    mode: input.mode,
    operation: input.operation ?? 'none',
    skipBlanks: Boolean(input.skipBlanks),
    transpose: Boolean(input.transpose),
  };
}

function stripAllBorders(style: CellStyle | undefined): CellStyle | undefined {
  if (!style) return undefined;
  if (!style.borders && !style.borderDetails) return style;
  const { borders: _borders, borderDetails: _borderDetails, ...remaining } = style;
  return Object.keys(remaining).length > 0 ? remaining : undefined;
}

function mergeNumberFormatStyle(existing: CellStyle | undefined, sourceNumberFormat: string | undefined): CellStyle | undefined {
  if (sourceNumberFormat !== undefined) {
    return existing ? { ...existing, numberFormat: sourceNumberFormat } : { numberFormat: sourceNumberFormat };
  }
  if (!existing || existing.numberFormat === undefined) return existing;
  const { numberFormat: _removed, ...rest } = existing;
  return Object.keys(rest).length > 0 ? rest : undefined;
}

function formulaOperand(content: CellContent): string {
  if (content.kind === 'blank') return '0';
  if (content.kind === 'number') return content.value < 0 ? `(${content.value})` : String(content.value);
  if (content.kind === 'formula') return `(${content.source.slice(1)})`;
  return '0';
}

function applyPasteOperation(dest: CellContent, src: CellContent, op: PasteOperation): CellContent | undefined {
  if (op === 'none') return src;
  if (src.kind === 'blank') {
    if (dest.kind === 'number' || dest.kind === 'formula') {
      return applyPasteOperation(dest, { kind: 'number', value: 0 }, op);
    }
    return dest;
  }
  if (src.kind === 'text' || src.kind === 'boolean' || src.kind === 'python') return undefined;
  if (dest.kind === 'text' || dest.kind === 'boolean' || dest.kind === 'python') return undefined;

  const destNum = dest.kind === 'blank' ? 0 : dest.kind === 'number' ? dest.value : undefined;
  const srcNum = src.kind === 'number' ? src.value : undefined;
  if (destNum !== undefined && srcNum !== undefined) {
    if (op === 'add') return { kind: 'number', value: destNum + srcNum };
    if (op === 'subtract') return { kind: 'number', value: destNum - srcNum };
    if (op === 'multiply') return { kind: 'number', value: destNum * srcNum };
    if (srcNum === 0) return { kind: 'formula', source: `=${destNum < 0 ? `(${destNum})` : destNum}/0` };
    const quotient = destNum / srcNum;
    return Number.isFinite(quotient)
      ? { kind: 'number', value: quotient }
      : { kind: 'formula', source: `=${formulaOperand(dest)}/${formulaOperand(src)}` };
  }
  const symbol = op === 'add' ? '+' : op === 'subtract' ? '-' : op === 'multiply' ? '*' : '/';
  return { kind: 'formula', source: `=${formulaOperand(dest)}${symbol}${formulaOperand(src)}` };
}

function isPivotOccupied(basis: WorkbookSnapshot, sheetId: string, area: ReferenceBox): boolean {
  return Boolean(basis.document.pivots?.some(pivot =>
    pivot.target.sheetId === sheetId &&
    intersection(box(pivot.extent ?? { row: pivot.target.row, column: pivot.target.column, rows: 1, columns: 1 }), area)));
}

function isTableOccupied(basis: WorkbookSnapshot, sheetId: string, area: ReferenceBox): boolean {
  return basis.document.names.some(name =>
    name.isTable && !name.area.invalid && name.area.sheetId === sheetId && intersection(box(name.area), area));
}

export function pasteText(basis: WorkbookSnapshot, target: EditRange, text: string, modeOrOptions: PasteMode | PasteSpecialOptions,
  locale: string, makeId: () => string): SetCellsCommand {
  const options = normalizePasteOptions(modeOrOptions);
  const { mode, operation, skipBlanks, transpose } = options;
  requireDocument(mode !== 'link', 'Paste Link requires an in-workbook clipboard selection.');
  requireDocument(
    mode !== 'formats' && mode !== 'comments' && mode !== 'validation' && mode !== 'columnWidths',
    'This Paste Special mode requires an in-workbook clipboard selection.',
  );
  const fields = parseTsv(text);
  const rawRows = fields.length;
  const rawColumns = fields[0]!.length;
  const effRows = transpose ? rawColumns : rawRows;
  const effColumns = transpose ? rawRows : rawColumns;
  const { sheet, range, tileRows, tileColumns } = destination(basis, target, effRows, effColumns, false);
  const into = box(range);
  assertSheetUnlockedForEdit(sheet, range, unlockedRangesForSheet(basis, sheet.id));
  assertNoPartialCseOverlap(sheet, [range]);
  requireDocument(!isPivotOccupied(basis, sheet.id, into), 'Cannot paste over a PivotTable.');

  const edits: CellEdit[] = [];
  const preserveStyle = mode !== 'all' && mode !== 'allExceptBorders' && mode !== 'valuesAndSourceFormatting';
  const pasteNumberFormats = mode === 'formulasAndNumberFormats' || mode === 'valuesAndNumberFormats';
  const valuesOnly = mode === 'values' || mode === 'valuesAndNumberFormats' || mode === 'valuesAndSourceFormatting';
  for (let tr = 0; tr < tileRows; tr++) {
    for (let tc = 0; tc < tileColumns; tc++) {
      fields.forEach((rowFields, y) => rowFields.forEach((field, x) => {
        if (skipBlanks && !field.quoted && field.text === '') return;
        const isFormula = !field.quoted && field.text.startsWith('=');
        const destRow = range.row + tr * effRows + (transpose ? x : y);
        const destCol = range.column + tc * effColumns + (transpose ? y : x);
        const at = point(range.sheetId, destRow, destCol);
        const existing = findCell(sheet, at);
        requireDocument(!existing?.spillOwner, 'Cannot paste over a generated spill cell.');
        const resolvedDestStyle = preserveStyle && !pasteNumberFormats ? undefined : resolvedCellStyle(sheet, at, existing);
        const parsedContent: CellContent = field.quoted || (valuesOnly && isFormula)
          ? { kind: 'text', value: field.text }
          : parseEntry(field.text, resolvedDestStyle, locale, { makeId });
        const finalContent = operation === 'none'
          ? parsedContent
          : applyPasteOperation(existing?.content ?? blank, parsedContent, operation);
        if (finalContent === undefined) return;
        const inferredFmt = !field.quoted && !(valuesOnly && isFormula) && parsedContent.kind === 'number' && !valuesOnly
          ? inferEntryNumberFormat(field.text, resolvedDestStyle, undefined, locale)
          : undefined;
        const quotePrefixed = !field.quoted && !(valuesOnly && isFormula) && isQuotePrefixedEntry(field.text, resolvedDestStyle);
        const hadQuotePrefix = Boolean(existing?.style?.quotePrefix);
        const quotePrefixChanged = quotePrefixed !== hadQuotePrefix;
        const baseStyle = pasteNumberFormats
          ? mergeNumberFormatStyle(existing?.style, inferredFmt)
          : inferredFmt
            ? { ...existing?.style, numberFormat: inferredFmt }
            : existing?.style;
        let stylePatch: CellStyle | undefined = baseStyle;
        if (quotePrefixChanged) {
          if (quotePrefixed) {
            stylePatch = { ...baseStyle, quotePrefix: true };
          } else if (baseStyle) {
            const { quotePrefix: _removed, ...rest } = baseStyle;
            stylePatch = Object.keys(rest).length > 0 ? rest : undefined;
          }
        }
        const updateStyle = pasteNumberFormats || inferredFmt !== undefined || quotePrefixChanged;
        edits.push({
          target: at,
          content: finalContent,
          ...(updateStyle && { preserveStyle: false, ...(stylePatch !== undefined && { style: stylePatch }) }),
          resetCache: true,
        });
      }));
    }
  }
  return command('Paste text', edits);
}

function valueOf(cell: CellDocument | null): CellContent {
  if (cell?.content.kind === 'python') {
    const value = cell.content.block?.lastValue;
    if (!value) return blank;
    requireDocument(value.kind !== 'error', 'Paste Values requires a valid Python result.');
    if (value.kind === 'number') return { kind: 'number', value: value.value };
    if (value.kind === 'boolean') return { kind: 'boolean', value: value.value };
    return { kind: 'text', value: value.value };
  }
  if (cell?.spillKind === 'formula' && cell.spillOwner) {
    if (cell.content.kind !== 'blank') return cell.content;
    if (!cell.cache) return blank;
    requireDocument(cell.cache.kind !== 'error', 'Paste Values requires a valid scalar formula result.');
    return cell.cache;
  }
  if (cell?.content.kind !== 'formula') return cell?.content ?? blank;
  requireDocument(cell.cache && cell.cache.kind !== 'error', 'Paste Values requires a valid scalar formula result.');
  return cell.cache;
}

interface Transfer {
  readonly rewrite: (source: string) => string;
  readonly rewritePython: (block: PythonBlock) => PythonBlock;
  readonly cut: boolean;
}

function pasteColumnWidths(basis: WorkbookSnapshot, target: EditRange, block: ClipboardBlock): WorkbookCommand {
  const sheet = checkedSheet(basis, target);
  const srcCols = block.range.columns;
  const destCols = target.columns === 1 ? srcCols : target.columns;
  requireDocument(destCols % srcCols === 0 && target.column + destCols - 1 <= limits.columns,
    'Paste selection must match clipboard column widths or be a single column.');
  const widths = block.columnWidths ?? Array.from({ length: srcCols }, () => undefined);
  const colDims = new Map(sheet.columns.map(dim => [dim.index, dim]));
  for (let i = 0; i < destCols; i++) {
    const colIndex = target.column + i;
    const width = widths[i % srcCols];
    const existing = colDims.get(colIndex);
    if (width !== undefined) {
      colDims.set(colIndex, { ...(existing ?? { index: colIndex }), size: width });
    } else if (existing) {
      const { size: _removed, ...rest } = existing;
      if (!rest.hidden && rest.style === undefined) colDims.delete(colIndex);
      else colDims.set(colIndex, rest);
    }
  }
  const nextSheet: SheetDocument = {
    ...sheet,
    columns: [...colDims.values()].sort((a, b) => a.index - b.index),
  };
  return {
    kind: 'structure',
    label: 'Paste Column Widths',
    document: { ...basis.document, sheets: basis.document.sheets.map(s => s.id === sheet.id ? nextSheet : s) },
  };
}

function pasteContentForCell(
  original: CellDocument | null,
  sourceStyle: CellStyle | undefined,
  existing: CellDocument | undefined,
  destInheritedStyle: CellStyle | undefined,
  mode: PasteMode,
  operation: PasteOperation,
  transfer: Transfer,
  spillAnchorCaptured: boolean,
  pasteDataTableAsValue = false,
): {
  readonly content: CellContent;
  readonly style?: CellStyle;
  readonly preserveStyle: boolean;
  readonly richText?: readonly CellTextRun[];
  readonly preserveRichText?: boolean;
  readonly resetCache: boolean;
} | undefined {
  if (mode === 'formats') {
    const reconciled = reconcileClearedStyle(sourceStyle, destInheritedStyle);
    const nextRichText = existing?.content.kind === 'text' && existing.richText?.length
      ? propagateCellFontStyleToRuns(existing.richText, existing.style, reconciled)
      : undefined;
    return {
      content: existing?.content ?? blank,
      ...(reconciled !== undefined && { style: reconciled }),
      preserveStyle: false,
      ...(existing?.richText?.length ? {
        preserveRichText: false,
        ...(nextRichText !== undefined && { richText: nextRichText }),
      } : {}),
      resetCache: false,
    };
  }
  const valuesOnly = mode === 'values' || mode === 'valuesAndNumberFormats' || mode === 'valuesAndSourceFormatting';
  const spillChild = original?.spillKind === 'formula' && Boolean(original.spillOwner);
  let content: CellContent = pasteDataTableAsValue
    ? valueOf(original)
    : spillChild
      ? (valuesOnly || !spillAnchorCaptured ? valueOf(original) : blank)
      : (valuesOnly ? valueOf(original) : original?.content ?? blank);
  if (content.kind === 'formula') content = { kind: 'formula', source: transfer.rewrite(content.source) };
  if (content.kind === 'python') {
    const block = transfer.rewritePython(content.block ?? { id: content.blockId, source: content.source, bindings: [] });
    content = { kind: 'python', blockId: block.id, source: block.source, block };
  }
  if (operation !== 'none') {
    const operated = applyPasteOperation(existing?.content ?? blank, content, operation);
    if (operated === undefined) return undefined;
    content = operated;
  }
  const copiedRichText =
    !valuesOnly && operation === 'none' && content.kind === 'text' && original?.content.kind === 'text' && original.richText?.length
      ? original.richText
      : undefined;
  if (mode === 'all' || mode === 'valuesAndSourceFormatting') {
    const reconciled = reconcileClearedStyle(sourceStyle, destInheritedStyle);
    const normalizedRichText = copiedRichText
      ? normalizeCellTextRuns(copiedRichText, reconciled ?? destInheritedStyle)
      : undefined;
    return {
      content,
      ...(reconciled !== undefined && { style: reconciled }),
      preserveStyle: false,
      preserveRichText: false,
      ...(normalizedRichText !== undefined && { richText: normalizedRichText }),
      resetCache: true,
    };
  }
  if (mode === 'allExceptBorders') {
    const stripped = stripAllBorders(sourceStyle);
    const reconciled = reconcileClearedStyle(stripped, destInheritedStyle);
    const normalizedRichText = copiedRichText
      ? normalizeCellTextRuns(copiedRichText, reconciled ?? destInheritedStyle)
      : undefined;
    return {
      content,
      ...(reconciled !== undefined && { style: reconciled }),
      preserveStyle: false,
      preserveRichText: false,
      ...(normalizedRichText !== undefined && { richText: normalizedRichText }),
      resetCache: true,
    };
  }
  if (mode === 'formulasAndNumberFormats' || mode === 'valuesAndNumberFormats') {
    const merged = mergeNumberFormatStyle(existing?.style ?? destInheritedStyle, sourceStyle?.numberFormat);
    const reconciled = reconcileClearedStyle(merged, destInheritedStyle);
    return {
      content,
      ...(reconciled !== undefined && { style: reconciled }),
      preserveStyle: false,
      preserveRichText: false,
      ...(copiedRichText !== undefined && { richText: copiedRichText }),
      resetCache: true,
    };
  }
  return {
    content,
    preserveStyle: true,
    preserveRichText: false,
    ...(copiedRichText !== undefined && { richText: copiedRichText }),
    resetCache: true,
  };
}

export function pasteBlock(basis: WorkbookSnapshot, target: EditRange, block: ClipboardBlock,
  modeOrOptions: PasteMode | PasteSpecialOptions, makeId: () => string): WorkbookCommand {
  requireDocument(basis.sessionId === block.sessionId, 'The internal clipboard belongs to another workbook session.');
  const options = normalizePasteOptions(modeOrOptions);
  const { mode, operation, skipBlanks, transpose } = options;
  const isPlainAll = mode === 'all' && operation === 'none' && !skipBlanks && !transpose;
  requireDocument(!block.cut || isPlainAll && block.authoredRevision === basis.authoredRevision,
    'Cut source changed or paste mode is not All. Cut the selection again.');

  if (mode === 'columnWidths') {
    return pasteColumnWidths(basis, target, block);
  }

  if (block.external) {
    requireDocument(mode !== 'link', 'Paste Link is only available for in-workbook copies.');
    requireDocument(mode !== 'comments', 'Comments are not included in external clipboard data.');
    requireDocument(mode !== 'validation', 'Data Validation is not included in external clipboard data.');
  }

  const effRows = transpose ? block.range.columns : block.range.rows;
  const effColumns = transpose ? block.range.rows : block.range.columns;
  const { sheet, range, scalarInMerge, tileRows, tileColumns } = destination(
    basis, target, effRows, effColumns, block.cut,
  );
  const sourceSheet = block.external ? sheet : checkedSheet(basis, block.range);
  if (mode === 'formats') {
    assertSheetPermission(sheet, 'formatCells');
  } else if (mode === 'comments') {
    assertSheetPermission(sheet, 'objects');
  } else {
    assertSheetUnlockedForEdit(sheet, range, unlockedRangesForSheet(basis, sheet.id));
  }
  if (block.cut) {
    assertSheetUnlockedForEdit(sourceSheet, block.range, unlockedRangesForSheet(basis, sourceSheet.id));
  }
  const from = box(block.range), into = box(range);
  const dr = range.row - block.range.row, dc = range.column - block.range.column;
  if (block.cut && sourceSheet === sheet && dr === 0 && dc === 0) return command('Move cells', []);

  const writesCells = mode !== 'comments' && mode !== 'validation';
  const mutatesContent = writesCells && mode !== 'formats';
  if (mutatesContent || mode === 'validation') {
    if (mutatesContent) assertNoPartialCseOverlap(sheet, [range]);
    requireDocument(!isPivotOccupied(basis, sheet.id, into), 'Cannot paste over a PivotTable.');
  }
  if (block.cut) {
    assertNoPartialCseOverlap(sourceSheet, [block.range]);
  }

  const sourceTables = block.external ? [] : tablesOnSheet(basis.document, sourceSheet.id);
  const destTables = tablesOnSheet(basis.document, sheet.id);
  const move: ReferenceMove = { sourceSheet: sourceSheet.name, destinationSheet: sheet.name, from, dr, dc };
  const transferFor = (cellDr: number, cellDc: number, qualifyTableName?: string): Transfer => ({
    cut: block.cut,
    rewrite: source => {
      if (block.external) return source;
      const shifted = block.cut ? moveReferences(source, sourceSheet.name, sheet.name, move) : copyReferences(source, cellDr, cellDc);
      return qualifyTableName ? qualifyStructuredReferences(shifted, qualifyTableName) : shifted;
    },
    rewritePython: prior => {
      if (block.cut) return transformPythonBlock(prior, reference =>
        moveReferences(reference, sourceSheet.name, sheet.name, move));
      const id = makeId();
      const translated = transformPythonBlock(prior, reference => copyReferences(reference, cellDr, cellDc));
      return { ...translated, id, status: 'never', placements: [] };
    },
  });

  const capturedIds = new Set(block.cells.filter((c): c is CellDocument => c !== null).map(c => c.id));
  const edits = new Map<string, CellEdit>();
  const add = (edit: CellEdit) => edits.set(edit.target.sheetId + ':' + cellKey(edit.target), edit);
  const skippedBlankCoords = skipBlanks ? new Set<number>() : undefined;

  if (block.cut) {
    for (const original of block.cells) if (original && !original.spillOwner) {
      add({ target: point(sourceSheet.id, original.row, original.column), content: blank, preserveStyle: false });
    }
  }

  for (let tr = 0; tr < tileRows; tr++) {
    for (let tc = 0; tc < tileColumns; tc++) {
      block.cells.forEach((original, index) => {
        const srcR = Math.floor(index / block.range.columns);
        const srcC = index % block.range.columns;
        const destRow = range.row + tr * effRows + (transpose ? srcC : srcR);
        const destCol = range.column + tc * effColumns + (transpose ? srcR : srcC);
        const isBlankSource = !original || (original.content.kind === 'blank' && !(original.spillKind === 'formula' && original.cache));
        if (skipBlanks && isBlankSource) {
          skippedBlankCoords?.add(cellKey({ row: destRow, column: destCol }));
          return;
        }
        if (!writesCells) return;
        const at = point(sheet.id, destRow, destCol);
        const existing = findCell(sheet, at);
        if (mutatesContent) {
          requireDocument(!existing?.spillOwner, 'Cannot paste over a generated spill cell.');
        }
        const cellDr = block.external ? 0 : destRow - (block.range.row + srcR);
        const cellDc = block.external ? 0 : destCol - (block.range.column + srcC);
        const srcTable = tableAt(sourceTables, { row: block.range.row + srcR, column: block.range.column + srcC });
        const destTable = tableAt(destTables, { row: destRow, column: destCol });
        const qualifyTableName = srcTable && destTable?.id !== srcTable.id ? srcTable.name : undefined;
        const transfer = transferFor(cellDr, cellDc, qualifyTableName);
        const sourceStyle = block.styles ? (block.styles[index] ?? undefined) : original?.style;
        const destInherited = findRowStyle(sheet, destRow) ?? findColumnStyle(sheet, destCol);
        const spillAnchorCaptured = Boolean(original?.spillKind === 'formula' && original.spillOwner && capturedIds.has(original.spillOwner));
        const spillOwnerCell = original?.spillKind === 'formula' && original.spillOwner
          ? sourceSheet.cells.find(item => item.id === original.spillOwner)
          : undefined;
        const pasteDataTableAsValue = !transfer.cut && (isDataTableAnchor(original ?? undefined) || isDataTableAnchor(spillOwnerCell));
        const prepared = mode === 'link'
          ? {
              content: {
                kind: 'formula' as const,
                source: (sourceSheet.id === sheet.id ? '=' : '=' + quoteSheet(sourceSheet.name)) +
                  formulaAddress({ row: block.range.row + srcR, column: block.range.column + srcC }),
              },
              preserveStyle: true,
              resetCache: true,
            }
          : pasteContentForCell(original, sourceStyle, existing, destInherited, mode, operation, transfer, spillAnchorCaptured, pasteDataTableAsValue);
        if (!prepared) return;
        add({
          target: at,
          content: prepared.content,
          preserveStyle: prepared.preserveStyle,
          resetCache: prepared.resetCache,
          ...(prepared.preserveRichText !== undefined && { preserveRichText: prepared.preserveRichText }),
          ...(prepared.richText !== undefined && { richText: prepared.richText }),
          ...(prepared.style !== undefined && { style: prepared.style }),
          ...(transfer.cut && original && { cellId: original.id }),
          ...(prepared.content.kind === 'formula' && original?.requiresExternalCalculation && { requiresExternalCalculation: true }),
        });
      });
    }
  }

  if (block.cut) {
    for (const current of basis.document.sheets) for (const cell of current.cells) {
      if (cell.content.kind !== 'formula' || current.id === sourceSheet.id && includes(from, cell) ||
        current.id === sheet.id && includes(into, cell)) continue;
      const source = moveReferences(cell.content.source, current.name, current.name, move);
      if (source !== cell.content.source) add({
        target: point(current.id, cell.row, cell.column), content: { kind: 'formula', source }, resetCache: true,
        ...(cell.requiresExternalCalculation && { requiresExternalCalculation: true }),
      });
    }
  }

  const copyMerges = mode === 'all' || mode === 'allExceptBorders' || mode === 'formats';
  const merges = new Map<string, readonly CellExtent[]>();
  if (copyMerges && !scalarInMerge) {
    if (block.cut && block.merges.length) {
      merges.set(sourceSheet.id, sourceSheet.merges.filter(merge => !intersection(box(merge), from)));
    }
    const previous = merges.get(sheet.id) ?? sheet.merges;
    const remaining = previous.filter(merge => {
      if (!intersection(box(merge), into)) return true;
      requireDocument(contains(into, box(merge)), 'Select the complete merged area before pasting.');
      return false;
    });
    if (remaining.length !== previous.length || block.merges.length) {
      const tiledMerges: CellExtent[] = [];
      for (let tr = 0; tr < tileRows; tr++) {
        for (let tc = 0; tc < tileColumns; tc++) {
          for (const merge of block.merges) {
            const lr = merge.row - block.range.row;
            const lc = merge.column - block.range.column;
            const shifted: CellExtent = transpose
              ? {
                  row: range.row + tr * effRows + lc,
                  column: range.column + tc * effColumns + lr,
                  rows: merge.columns,
                  columns: merge.rows,
                }
              : {
                  row: range.row + tr * effRows + lr,
                  column: range.column + tc * effColumns + lc,
                  rows: merge.rows,
                  columns: merge.columns,
                };
            const shiftedBox = box(shifted);
            requireDocument(!isTableOccupied(basis, sheet.id, shiftedBox), 'Cannot paste merged cells into an Excel Table.');
            requireDocument(!isPivotOccupied(basis, sheet.id, shiftedBox), 'Cannot paste over a PivotTable.');
            tiledMerges.push(shifted);
          }
        }
      }
      merges.set(sheet.id, [...remaining, ...tiledMerges]);
    }
  }

  const names = block.cut ? basis.document.names.map(name => {
    if (name.area.invalid || name.area.sheetId !== sourceSheet.id || !intersection(box(name.area), from)) return name;
    if (!contains(from, box(name.area))) return { ...name, area: { ...name.area, invalid: true } };
    return { ...name, area: { ...name.area, sheetId: sheet.id, row: name.area.row + dr, column: name.area.column + dc } };
  }) : undefined;

  const pastePlacement = { from: boxToExtent(from), into: boxToExtent(into), effRows, effColumns, tileRows, tileColumns, transpose };
  const copyCf = mode === 'all' || mode === 'allExceptBorders' || mode === 'formats';
  const copySparklines = mode === 'all' || mode === 'allExceptBorders';
  const copyValidations = mode === 'all' || mode === 'allExceptBorders' || mode === 'validation';
  const copyComments = (mode === 'all' || mode === 'allExceptBorders' || mode === 'comments') && !scalarInMerge;
  const copyHyperlinks = (mode === 'all' || mode === 'allExceptBorders') && !scalarInMerge;

  const conditionalFormats = copyCf
    ? updateConditionalFormatsForPaste(basis.document.sheets, sourceSheet, sheet, pastePlacement, dr, dc, block.cut, move, makeId)
    : undefined;
  const sparklineGroups = copySparklines
    ? updateSparklineGroupsForPaste(basis.document.sheets, sourceSheet, sheet, pastePlacement, dr, dc, block.cut, move, makeId)
    : undefined;
  const dataValidations = copyValidations
    ? updateDataValidationsForPaste(basis.document.sheets, sourceSheet, sheet, pastePlacement, dr, dc, block.cut, move, makeId)
    : undefined;
  const commentUpdates = copyComments
    ? updateCommentsForPaste(sourceSheet, sheet, pastePlacement, block.comments ?? [], block.cut, skippedBlankCoords)
    : undefined;
  const hyperlinkUpdates = copyHyperlinks
    ? updateHyperlinksForPaste(sourceSheet, sheet, pastePlacement, block.hyperlinks ?? [], block.cut, skippedBlankCoords)
    : undefined;
  return { ...command(block.cut ? 'Move cells' : 'Paste cells', [...edits.values()]),
    ...(names && { names }),
    ...(merges.size > 0 && { merges: [...merges].map(([sheetId, ranges]) => ({ sheetId, ranges })) }),
    ...(conditionalFormats && conditionalFormats.length > 0 && { conditionalFormats }),
    ...(sparklineGroups && sparklineGroups.length > 0 && { sparklineGroups }),
    ...(dataValidations && dataValidations.length > 0 && { dataValidations }),
    ...(commentUpdates && commentUpdates.length > 0 && { comments: commentUpdates }),
    ...(hyperlinkUpdates && hyperlinkUpdates.length > 0 && { hyperlinks: hyperlinkUpdates }),
  };
}

export function fill(basis: WorkbookSnapshot, range: EditRange, direction: FillDirection, makeId: () => string): SetCellsCommand {
  const sheet = checkedSheet(basis, range);
  assertSheetUnlockedForEdit(sheet, range, unlockedRangesForSheet(basis, sheet.id));
  assertNoPartialCseOverlap(sheet, [range]);
  requireDocument(!sheet.merges.some(merge => intersection(box(merge), box(range))), 'Unmerge cells before filling this range.');
  const vertical = direction === 'down' || direction === 'up';
  const reverse = direction === 'up' || direction === 'left';
  const edgeRow = range.row + (direction === 'up' ? range.rows - 1 : 0);
  const edgeColumn = range.column + (direction === 'left' ? range.columns - 1 : 0);
  const edits: CellEdit[] = [];
  for (let distance = 1; distance < (vertical ? range.rows : range.columns); distance++) {
    const shift = reverse ? -distance : distance;
    const dr = vertical ? shift : 0, dc = vertical ? 0 : shift;
    for (let i = 0; i < (vertical ? range.columns : range.rows); i++) {
      const row = edgeRow + (vertical ? 0 : i), column = edgeColumn + (vertical ? i : 0);
      const original = findCell(sheet, { row, column });
      requireDocument(!original?.spillOwner && !(original?.content.kind === 'python' && original.content.block?.spillActive),
        'Fill the complete Python spill.');
      const at = point(sheet.id, row + dr, column + dc);
      const prepared = pasteContentForCell(original ?? null, original?.style, undefined, undefined, 'all', 'none', {
        cut: false,
        rewrite: source => copyReferences(source, dr, dc),
        rewritePython: prior => ({ ...transformPythonBlock(prior, reference => copyReferences(reference, dr, dc)),
          id: makeId(), status: 'never', placements: [] }),
      }, false)!;
      edits.push({
        target: at,
        content: prepared.content,
        preserveStyle: prepared.preserveStyle,
        resetCache: prepared.resetCache,
        ...(prepared.preserveRichText !== undefined && { preserveRichText: prepared.preserveRichText }),
        ...(prepared.richText !== undefined && { richText: prepared.richText }),
        ...(prepared.style !== undefined && { style: prepared.style }),
        ...(prepared.content.kind === 'formula' && original?.requiresExternalCalculation && { requiresExternalCalculation: true }),
      });
    }
  }
  const cfRules = updateConditionalFormatsForFill(sheet, range, direction);
  const sparkGroups = updateSparklineGroupsForFill(sheet, range, direction);
  const dvRules = updateDataValidationsForFill(sheet, range, direction);
  return {
    ...command('Fill ' + direction, edits),
    ...(cfRules !== sheet.conditionalFormats && {
      conditionalFormats: [{ sheetId: sheet.id, rules: cfRules ?? [] }],
    }),
    ...(sparkGroups !== sheet.sparklineGroups && {
      sparklineGroups: [{ sheetId: sheet.id, groups: sparkGroups ?? [] }],
    }),
    ...(dvRules !== sheet.dataValidations && {
      dataValidations: [{ sheetId: sheet.id, rules: dvRules ?? [] }],
    }),
  };
}

function stripBorderSides(style: CellStyle, sides: readonly ('top' | 'bottom' | 'left' | 'right')[]): CellStyle | undefined {
  if (!style.borderDetails && !style.borders) return style;
  const details = { ...style.borderDetails };
  let legacy = style.borders ?? '';
  const originalLegacy = legacy;
  let changed = false;
  for (const side of sides) {
    if (details[side]) { delete details[side]; changed = true; }
    legacy = legacy.replace(side[0]!, '');
  }
  if (!changed && legacy === originalLegacy) return style;
  const { borders: _legacy, borderDetails: _details, ...remaining } = style;
  const result = { ...remaining, ...(legacy && { borders: legacy }),
    ...(Object.keys(details).length > 0 && { borderDetails: details }) };
  return Object.keys(result).length ? result : undefined;
}

function reconcileClearedStyle(style: CellStyle | undefined, inherited: CellStyle | undefined): CellStyle | undefined {
  const normalized = style && Object.keys(style).length ? style : undefined;
  if (normalized) return equalDto(normalized, inherited) ? undefined : normalized;
  return inherited ? {} : undefined;
}

export function clear(basis: WorkbookSnapshot, selections: readonly EditRange[], mode: ClearMode): WorkbookCommand {
  const label = mode === 'all'
    ? 'Clear All'
    : mode === 'contents'
      ? 'Clear Contents'
      : mode === 'formats'
        ? 'Clear Formats'
        : mode === 'comments'
          ? 'Clear Comments'
          : 'Clear Hyperlinks';
  const bySheet = new Map<SheetDocument, EditRange[]>();
  let hasAxisSpan = false;
  for (const selection of selections) {
    const sheet = checkedSheet(basis, selection);
    const area = expandMerges(selection, sheet);
    if (mode === 'formats') {
      assertSheetPermission(sheet, 'formatCells');
    } else if (mode === 'comments') {
      assertSheetPermission(sheet, 'objects');
    } else if (mode === 'contents' || mode === 'hyperlinks') {
      assertSheetUnlockedForEdit(sheet, area, unlockedRangesForSheet(basis, sheet.id));
    } else {
      assertSheetUnlockedForEdit(sheet, area, unlockedRangesForSheet(basis, sheet.id));
      assertSheetPermission(sheet, 'formatCells');
    }
    if (mode !== 'contents' && mode !== 'comments' && mode !== 'hyperlinks' && rangeSpanKind(area) !== 'cells') hasAxisSpan = true;
    const areas = bySheet.get(sheet) ?? [];
    areas.push(area);
    bySheet.set(sheet, areas);
  }
  if (mode === 'contents' || mode === 'all') {
    for (const [sheet, sheetAreas] of bySheet) {
      assertNoPartialCseOverlap(sheet, sheetAreas);
    }
  }
  if (mode === 'comments') {
    const commentUpdates: { readonly sheetId: string; readonly comments: readonly CellComment[] }[] = [];
    for (const [sheet, sheetAreas] of bySheet) {
      if (!sheet.comments?.length) continue;
      const remaining = sheet.comments.filter(comment => !sheetAreas.some(area => extentContainsCoord(area, comment)));
      if (remaining.length !== sheet.comments.length) {
        commentUpdates.push({ sheetId: sheet.id, comments: remaining });
      }
    }
    return {
      ...command(label, []),
      ...(commentUpdates.length > 0 && { comments: commentUpdates }),
    };
  }
  if (mode === 'hyperlinks') {
    const hyperlinkUpdates: { readonly sheetId: string; readonly hyperlinks: readonly CellHyperlink[] }[] = [];
    for (const [sheet, sheetAreas] of bySheet) {
      if (!sheet.hyperlinks?.length) continue;
      const remaining = sheet.hyperlinks.filter(link => !sheetAreas.some(area => extentContainsCoord(area, link)));
      if (remaining.length !== sheet.hyperlinks.length) {
        hyperlinkUpdates.push({ sheetId: sheet.id, hyperlinks: remaining });
      }
    }
    return {
      ...command(label, []),
      ...(hyperlinkUpdates.length > 0 && { hyperlinks: hyperlinkUpdates }),
    };
  }
  if (!hasAxisSpan) {
    const edits: CellEdit[] = [];
    const cfUpdates: { readonly sheetId: string; readonly rules: readonly ConditionalFormatRule[] }[] = [];
    const sparklineUpdates: { readonly sheetId: string; readonly groups: readonly SparklineGroup[] }[] = [];
    const dvUpdates: { readonly sheetId: string; readonly rules: readonly DataValidationRule[] }[] = [];
    const commentUpdates: { readonly sheetId: string; readonly comments: readonly CellComment[] }[] = [];
    const hyperlinkUpdates: { readonly sheetId: string; readonly hyperlinks: readonly CellHyperlink[] }[] = [];
    for (const [sheet, sheetAreas] of bySheet) {
      if (mode !== 'contents' && sheet.conditionalFormats?.length) {
        const nextRules = clearRulesInExtents(sheet.conditionalFormats, sheetAreas);
        if (nextRules !== sheet.conditionalFormats) {
          cfUpdates.push({ sheetId: sheet.id, rules: nextRules });
        }
      }
      if (mode === 'all' && sheet.sparklineGroups?.length) {
        const nextGroups = removeSparklinesInExtents(sheet.sparklineGroups, sheetAreas);
        if (nextGroups !== sheet.sparklineGroups) {
          sparklineUpdates.push({ sheetId: sheet.id, groups: nextGroups ?? [] });
        }
      }
      if (mode === 'all' && sheet.dataValidations?.length) {
        const nextValidations = clearDataValidationsInExtents(sheet.dataValidations, sheetAreas);
        if (nextValidations !== sheet.dataValidations) {
          dvUpdates.push({ sheetId: sheet.id, rules: nextValidations });
        }
      }
      if (mode === 'all' && sheet.comments?.length) {
        const remaining = sheet.comments.filter(comment => !sheetAreas.some(area => extentContainsCoord(area, comment)));
        if (remaining.length !== sheet.comments.length) {
          commentUpdates.push({ sheetId: sheet.id, comments: remaining });
        }
      }
      if (mode === 'all' && sheet.hyperlinks?.length) {
        const remaining = sheet.hyperlinks.filter(link => !sheetAreas.some(area => extentContainsCoord(area, link)));
        if (remaining.length !== sheet.hyperlinks.length) {
          hyperlinkUpdates.push({ sheetId: sheet.id, hyperlinks: remaining });
        }
      }
      const areas = sheetAreas.map(box);
      const cellMap = new Map(sheet.cells.map(cell => [cellKey(cell), cell]));
      const hyperlinkKeys = mode === 'formats' && sheet.hyperlinks?.length
        ? new Set(sheet.hyperlinks.map(link => cellKey(link)))
        : undefined;
      const touched = new Set<number>();
      for (const cell of sheet.cells) {
        const target = point(sheet.id, cell.row, cell.column);
        if (areas.some(area => includes(area, cell))) {
          touched.add(cellKey(cell));
          if (mode === 'contents') {
            edits.push({ target, content: blank, preserveStyle: true });
          } else {
            const inherited = findRowStyle(sheet, cell.row) ?? findColumnStyle(sheet, cell.column);
            const keepEmptyOverride = Boolean(inherited || hyperlinkKeys?.has(cellKey(cell)));
            edits.push({
              target,
              content: mode === 'formats' ? cell.content : blank,
              preserveStyle: false,
              preserveRichText: false,
              ...(keepEmptyOverride && { style: {} }),
            });
          }
        } else if (mode !== 'contents') {
          const effective = resolvedCellStyle(sheet, cell, cell);
          if (!effective) continue;
          const merge = sheet.merges.find(merge => merge.row === cell.row && merge.column === cell.column);
          const stripped = clearAdjacentBorders(effective, box(merge ?? { ...cell, rows: 1, columns: 1 }), areas);
          const inherited = findRowStyle(sheet, cell.row) ?? findColumnStyle(sheet, cell.column);
          const next = reconcileClearedStyle(stripped, inherited);
          if (!equalDto(next, cell.style)) {
            touched.add(cellKey(cell));
            edits.push({ target, content: cell.content, preserveStyle: false, ...(next !== undefined && { style: next }) });
          }
        }
      }
      if (mode !== 'contents' && (sheet.rows.some(r => r.style) || sheet.columns.some(c => c.style))) {
        for (const area of areas) {
          const hasStyledAxis = (() => {
            for (const r of sheet.rows) if (r.style && r.index >= area.top && r.index <= area.bottom) return true;
            for (const c of sheet.columns) if (c.style && c.index >= area.left && c.index <= area.right) return true;
            return false;
          })();
          if (hasStyledAxis) {
            const areaRows = area.bottom - area.top + 1;
            const areaCols = area.right - area.left + 1;
            requireDocument(areaRows * areaCols <= limits.cells, 'Format selection is too large.');
            for (let row = area.top; row <= area.bottom; row++) {
              for (let column = area.left; column <= area.right; column++) {
                const key = cellKey({ row, column });
                if (touched.has(key)) continue;
                const inherited = findRowStyle(sheet, row) ?? findColumnStyle(sheet, column);
                if (!inherited) continue;
                touched.add(key);
                edits.push({ target: point(sheet.id, row, column), content: blank, preserveStyle: false, style: {} });
              }
            }
          }
          // Clear adjacent borders on unpopulated cells inheriting an axis border along the outer edges.
          const perimeterEdges: { row: number; column: number; side: 'top' | 'bottom' | 'left' | 'right' }[] = [];
          if (area.top > 1 && area.right - area.left + 1 <= limits.cells) {
            for (let c = area.left; c <= area.right; c++) perimeterEdges.push({ row: area.top - 1, column: c, side: 'bottom' });
          }
          if (area.bottom < limits.rows && area.right - area.left + 1 <= limits.cells) {
            for (let c = area.left; c <= area.right; c++) perimeterEdges.push({ row: area.bottom + 1, column: c, side: 'top' });
          }
          if (area.left > 1 && area.bottom - area.top + 1 <= limits.cells) {
            for (let r = area.top; r <= area.bottom; r++) perimeterEdges.push({ row: r, column: area.left - 1, side: 'right' });
          }
          if (area.right < limits.columns && area.bottom - area.top + 1 <= limits.cells) {
            for (let r = area.top; r <= area.bottom; r++) perimeterEdges.push({ row: r, column: area.right + 1, side: 'left' });
          }
          for (const { row, column, side } of perimeterEdges) {
            const key = cellKey({ row, column });
            if (touched.has(key) || cellMap.has(key)) continue;
            const inherited = findRowStyle(sheet, row) ?? findColumnStyle(sheet, column);
            if (!inherited?.borderDetails && !inherited?.borders) continue;
            const stripped = stripBorderSides(inherited, [side]);
            if (equalDto(stripped, inherited)) continue;
            touched.add(key);
            const next = reconcileClearedStyle(stripped, inherited);
            edits.push({ target: point(sheet.id, row, column), content: blank, preserveStyle: false,
              ...(next !== undefined && { style: next }) });
          }
        }
      }
    }
    return {
      ...command(label, edits),
      ...(cfUpdates.length > 0 && { conditionalFormats: cfUpdates }),
      ...(sparklineUpdates.length > 0 && { sparklineGroups: sparklineUpdates }),
      ...(dvUpdates.length > 0 && { dataValidations: dvUpdates }),
      ...(commentUpdates.length > 0 && { comments: commentUpdates }),
      ...(hyperlinkUpdates.length > 0 && { hyperlinks: hyperlinkUpdates }),
    };
  }

  const edits: CellEdit[] = [];
  const nextSheets = new Map<string, SheetDocument>();
  for (const [sheet, sheetAreas] of bySheet) {
    const areas = sheetAreas.map(box);
    const rowDims = new Map(sheet.rows.map(dim => [dim.index, dim]));
    const colDims = new Map(sheet.columns.map(dim => [dim.index, dim]));
    const clearedCellKeys = new Set<number>();
    const pending = new Map<number, { row: number; column: number; prior: CellDocument | undefined; content: CellContent; style: CellStyle | undefined }>();

    function recordPending(row: number, column: number, content: CellContent, style: CellStyle | undefined) {
      const key = cellKey({ row, column });
      const existing = pending.get(key);
      const prior = existing ? existing.prior : findCell(sheet, { row, column });
      pending.set(key, { row, column, prior, content, style });
      requireDocument(pending.size <= limits.cells, 'Format selection is too large.');
    }

    for (const area of areas) {
      const span = rangeSpanKind({ row: area.top, column: area.left, rows: area.bottom - area.top + 1, columns: area.right - area.left + 1 });
      if (span === 'sheet') {
        for (const [idx, dim] of rowDims) {
          if (dim.style === undefined) continue;
          const { style: _removed, ...rest } = dim;
          if (isDimensionEmpty(rest)) rowDims.delete(idx);
          else rowDims.set(idx, rest);
        }
        for (const [idx, dim] of colDims) {
          if (dim.style === undefined) continue;
          const { style: _removed, ...rest } = dim;
          if (isDimensionEmpty(rest)) colDims.delete(idx);
          else colDims.set(idx, rest);
        }
      } else if (span === 'columns') {
        for (let c = area.left; c <= area.right; c++) {
          const dim = colDims.get(c);
          if (dim?.style !== undefined) {
            const { style: _removed, ...rest } = dim;
            if (isDimensionEmpty(rest)) colDims.delete(c);
            else colDims.set(c, rest);
          }
        }
        for (const [r] of rowDims) {
          if (rowDims.get(r)?.style === undefined) continue;
          for (let c = area.left; c <= area.right; c++) {
            const key = cellKey({ row: r, column: c });
            clearedCellKeys.add(key);
            const existing = pending.get(key)?.prior ?? findCell(sheet, { row: r, column: c });
            const content = mode === 'formats' ? existing?.content ?? blank : blank;
            recordPending(r, c, content, undefined);
          }
        }
        if (area.left > 1) {
          const prevDim = colDims.get(area.left - 1);
          if (prevDim?.style) {
            const stripped = stripBorderSides(prevDim.style, ['right']);
            const { style: _old, ...rest } = prevDim;
            const nextDim: AxisDimension = { ...rest, ...(stripped && { style: stripped }) };
            if (isDimensionEmpty(nextDim)) colDims.delete(prevDim.index);
            else colDims.set(prevDim.index, nextDim);
          }
        }
        if (area.right < limits.columns) {
          const nextAxis = colDims.get(area.right + 1);
          if (nextAxis?.style) {
            const stripped = stripBorderSides(nextAxis.style, ['left']);
            const { style: _old, ...rest } = nextAxis;
            const nextDim: AxisDimension = { ...rest, ...(stripped && { style: stripped }) };
            if (isDimensionEmpty(nextDim)) colDims.delete(nextAxis.index);
            else colDims.set(nextAxis.index, nextDim);
          }
        }
      } else if (span === 'rows') {
        for (let r = area.top; r <= area.bottom; r++) {
          const dim = rowDims.get(r);
          if (dim?.style !== undefined) {
            const { style: _removed, ...rest } = dim;
            if (isDimensionEmpty(rest)) rowDims.delete(r);
            else rowDims.set(r, rest);
          }
        }
        for (const [c] of colDims) {
          if (colDims.get(c)?.style === undefined) continue;
          for (let r = area.top; r <= area.bottom; r++) {
            const key = cellKey({ row: r, column: c });
            clearedCellKeys.add(key);
            const existing = pending.get(key)?.prior ?? findCell(sheet, { row: r, column: c });
            const content = mode === 'formats' ? existing?.content ?? blank : blank;
            recordPending(r, c, content, undefined);
          }
        }
        if (area.top > 1) {
          const prevDim = rowDims.get(area.top - 1);
          if (prevDim?.style) {
            const stripped = stripBorderSides(prevDim.style, ['bottom']);
            const { style: _old, ...rest } = prevDim;
            const nextDim: AxisDimension = { ...rest, ...(stripped && { style: stripped }) };
            if (isDimensionEmpty(nextDim)) rowDims.delete(prevDim.index);
            else rowDims.set(prevDim.index, nextDim);
          }
        }
        if (area.bottom < limits.rows) {
          const nextAxis = rowDims.get(area.bottom + 1);
          if (nextAxis?.style) {
            const stripped = stripBorderSides(nextAxis.style, ['top']);
            const { style: _old, ...rest } = nextAxis;
            const nextDim: AxisDimension = { ...rest, ...(stripped && { style: stripped }) };
            if (isDimensionEmpty(nextDim)) rowDims.delete(nextAxis.index);
            else rowDims.set(nextAxis.index, nextDim);
          }
        }
      } else {
        const areaRows = area.bottom - area.top + 1;
        const areaCols = area.right - area.left + 1;
        requireDocument(areaRows * areaCols <= limits.cells, 'Format selection is too large.');
        for (let r = area.top; r <= area.bottom; r++) {
          for (let c = area.left; c <= area.right; c++) {
            const key = cellKey({ row: r, column: c });
            clearedCellKeys.add(key);
            const existing = pending.get(key)?.prior ?? findCell(sheet, { row: r, column: c });
            const content = mode === 'formats' ? existing?.content ?? blank : blank;
            recordPending(r, c, content, undefined);
          }
        }
      }
    }

    for (const cell of sheet.cells) {
      const key = cellKey(cell);
      if (areas.some(area => includes(area, cell))) {
        clearedCellKeys.add(key);
        const content = mode === 'formats' ? cell.content : blank;
        recordPending(cell.row, cell.column, content, undefined);
      } else if (!clearedCellKeys.has(key) && cell.style) {
        const merge = sheet.merges.find(merge => merge.row === cell.row && merge.column === cell.column);
        const style = clearAdjacentBorders(cell.style, box(merge ?? { ...cell, rows: 1, columns: 1 }), areas);
        if (style !== cell.style) recordPending(cell.row, cell.column, cell.content, style);
      }
    }

    for (const { row, column, prior, content, style } of pending.values()) {
      const inherited = rowDims.get(row)?.style ?? colDims.get(column)?.style;
      const finalStyle = reconcileClearedStyle(style, inherited);
      if (equalDto(content, prior?.content ?? blank) && equalDto(finalStyle, prior?.style)) continue;
      edits.push({ target: point(sheet.id, row, column), content, preserveStyle: false,
        ...(finalStyle !== undefined && { style: finalStyle }) });
    }

    const nextCf = mode !== 'contents' && sheet.conditionalFormats?.length
      ? clearRulesInExtents(sheet.conditionalFormats, sheetAreas)
      : sheet.conditionalFormats;
    const nextSparklines = mode === 'all' && sheet.sparklineGroups?.length
      ? removeSparklinesInExtents(sheet.sparklineGroups, sheetAreas)
      : sheet.sparklineGroups;
    const nextValidations = mode === 'all' && sheet.dataValidations?.length
      ? clearDataValidationsInExtents(sheet.dataValidations, sheetAreas)
      : sheet.dataValidations;
    const nextComments = mode === 'all' && sheet.comments?.length
      ? sheet.comments.filter(comment => !sheetAreas.some(area => extentContainsCoord(area, comment)))
      : sheet.comments;
    const nextHyperlinks = mode === 'all' && sheet.hyperlinks?.length
      ? sheet.hyperlinks.filter(link => !sheetAreas.some(area => extentContainsCoord(area, link)))
      : sheet.hyperlinks;
    const { conditionalFormats: _prevCf, sparklineGroups: _prevSp, dataValidations: _prevDv, comments: _prevComments, hyperlinks: _prevHyperlinks, ...sheetWithoutOverlays } = sheet;
    nextSheets.set(sheet.id, {
      ...sheetWithoutOverlays,
      rows: [...rowDims.values()].sort((a, b) => a.index - b.index),
      columns: [...colDims.values()].sort((a, b) => a.index - b.index),
      ...(nextCf && nextCf.length > 0 ? { conditionalFormats: nextCf } : {}),
      ...(nextSparklines && nextSparklines.length > 0 ? { sparklineGroups: nextSparklines } : {}),
      ...(nextValidations && nextValidations.length > 0 ? { dataValidations: nextValidations } : {}),
      ...(nextComments && nextComments.length > 0 ? { comments: nextComments } : {}),
      ...(nextHyperlinks && nextHyperlinks.length > 0 ? { hyperlinks: nextHyperlinks } : {}),
    });
  }
  return {
    kind: 'structure',
    label,
    document: { ...basis.document, sheets: basis.document.sheets.map(s => nextSheets.get(s.id) ?? s) },
    edits,
  };
}

function clearAdjacentBorders(style: CellStyle, cell: ReferenceBox, areas: readonly ReferenceBox[]): CellStyle | undefined {
  if (!style.borderDetails && !style.borders) return style;
  const details = { ...style.borderDetails };
  let legacy = style.borders ?? '';
  const originalLegacy = legacy;
  let changed = false;
  function remove(side: 'top' | 'bottom' | 'left' | 'right', letter: string) {
    if (details[side]) { delete details[side]; changed = true; }
    legacy = legacy.replace(letter, '');
  }
  for (const area of areas) {
    if (area.left <= cell.right && area.right >= cell.left) {
      if (area.bottom === cell.top - 1) remove('top', 't');
      if (area.top === cell.bottom + 1) remove('bottom', 'b');
    }
    if (area.top <= cell.bottom && area.bottom >= cell.top) {
      if (area.right === cell.left - 1) remove('left', 'l');
      if (area.left === cell.right + 1) remove('right', 'r');
    }
  }
  if (!changed && legacy === originalLegacy) return style;
  const { borders: _legacy, borderDetails: _details, ...remaining } = style;
  const result = { ...remaining, ...(legacy && { borders: legacy }),
    ...(Object.keys(details).length > 0 && { borderDetails: details }) };
  return Object.keys(result).length ? result : undefined;
}

export function autoSum(basis: WorkbookSnapshot, range: EditRange, aggregate: Aggregate): { command: SetCellsCommand; target: CellReference } {
  const sheet = checkedSheet(basis, range);
  requireDocument(range.rows === 1 || range.columns === 1, 'AutoSum accepts one row or column.');
  const { bottom, right } = box(range);
  let row = bottom, column = right;
  let first = { row: range.row, column: range.column };
  let last: Coordinate;
  const at = (row: number, column: number) => findCell(sheet, { row, column });
  const occupied = (row: number, column: number) => !!at(row, column) && at(row, column)!.content.kind !== 'blank';
  const numeric = (row: number, column: number) => {
    const cell = at(row, column);
    return cell?.content.kind === 'number' || cell?.content.kind === 'formula' && cell.cache?.kind === 'number';
  };
  if (range.rows > 1) {
    if (occupied(row, column)) row++;
    last = { row: row - 1, column };
  } else if (range.columns > 1) {
    if (occupied(row, column)) column++;
    last = { row, column: column - 1 };
  } else if (row > 1 && numeric(row - 1, column)) {
    first.row = row - 1;
    while (first.row > 1 && numeric(first.row - 1, column)) first.row--;
    last = { row: row - 1, column };
  } else {
    requireDocument(column > 1 && numeric(row, column - 1), 'Select a numeric range or a blank cell below or beside contiguous numbers.');
    first.column = column - 1;
    while (first.column > 1 && numeric(row, first.column - 1)) first.column--;
    last = { row, column: column - 1 };
  }
  requireDocument(row <= worksheetViewport.rows && column <= worksheetViewport.columns, 'AutoSum destination is outside the current grid view.');
  requireDocument(!occupied(row, column), 'AutoSum destination must be blank.');
  assertSheetUnlockedForEdit(sheet, { row, column, rows: 1, columns: 1 }, unlockedRangesForSheet(basis, sheet.id));
  const target = point(sheet.id, row, column);
  return { target, command: command('AutoSum', [{ target, content: {
    kind: 'formula', source: '=' + aggregate + '(' + formulaAddress(first) + ':' + formulaAddress(last) + ')',
  } }]) };
}

function clearRulesInExtents(
  rules: readonly ConditionalFormatRule[],
  cutouts: readonly CellExtent[],
): readonly ConditionalFormatRule[] {
  let changed = false;
  const next: ConditionalFormatRule[] = [];
  for (const rule of rules) {
    const remaining = subtractExtents(rule.appliesTo, cutouts);
    if (remaining.length !== rule.appliesTo.length ||
        remaining.some((a, i) => a !== rule.appliesTo[i])) {
      changed = true;
    }
    if (remaining.length > 0) {
      next.push(changed ? { ...rule, appliesTo: remaining } : rule);
    }
  }
  return changed ? normalizeRulePriorities(next) : rules;
}

interface AreaRuleAdapter<T extends { readonly id: string }> {
  readonly getRules: (sheet: SheetDocument) => readonly T[] | undefined;
  readonly getAreas: (rule: T) => readonly CellExtent[];
  readonly withAreas: (rule: T, areas: readonly CellExtent[]) => T;
  readonly cloneForPaste: (rule: T, id: string, areas: readonly CellExtent[]) => T;
  readonly rewrite: (rule: T, fn: (source: string) => string) => T;
  readonly finalize: (rules: readonly T[]) => readonly T[];
  readonly maxAreas: number;
}

const cfRuleAdapter: AreaRuleAdapter<ConditionalFormatRule> = {
  getRules: s => s.conditionalFormats,
  getAreas: r => r.appliesTo,
  withAreas: (r, appliesTo) => ({ ...r, appliesTo }),
  cloneForPaste: (r, id, appliesTo) => ({ ...r, id, appliesTo }),
  rewrite: rewriteConditionalFormatFormulas,
  finalize: normalizeRulePriorities,
  maxAreas: conditionalFormatLimits.areasPerRule,
};

const dvRuleAdapter: AreaRuleAdapter<DataValidationRule> = {
  getRules: s => s.dataValidations,
  getAreas: r => r.sqref,
  withAreas: (r, sqref) => ({ ...r, sqref }),
  cloneForPaste: (r, id, sqref) => ({ ...r, id, sqref }),
  rewrite: rewriteDataValidationRuleFormulas,
  finalize: rules => rules,
  maxAreas: dataValidationLimits.areasPerRule,
};

function updateAreaRulesForFill<T extends { readonly id: string }>(
  sheet: SheetDocument,
  range: CellExtent,
  direction: FillDirection,
  adapter: AreaRuleAdapter<T>,
): readonly T[] | undefined {
  const existing = adapter.getRules(sheet);
  if (!existing || existing.length === 0) return existing;
  const vertical = direction === 'down' || direction === 'up';
  if ((vertical && range.rows <= 1) || (!vertical && range.columns <= 1)) return existing;
  const sourceEdge: CellExtent =
    direction === 'down' ? { row: range.row, column: range.column, rows: 1, columns: range.columns }
      : direction === 'up' ? { row: range.row + range.rows - 1, column: range.column, rows: 1, columns: range.columns }
      : direction === 'right' ? { row: range.row, column: range.column, rows: range.rows, columns: 1 }
      : { row: range.row, column: range.column + range.columns - 1, rows: range.rows, columns: 1 };
  const fillTarget = subtractExtent(range, sourceEdge)[0];
  if (!fillTarget) return existing;

  let changed = false;
  const next: T[] = [];
  for (const rule of existing) {
    const ruleAreas = adapter.getAreas(rule);
    const hits = ruleAreas.flatMap(a => {
      const h = intersectExtent(a, sourceEdge);
      return h ? [h] : [];
    });
    const base = subtractExtents(ruleAreas, [fillTarget]);
    if (hits.length === 0) {
      if (base.length !== ruleAreas.length || base.some((a, i) => a !== ruleAreas[i])) {
        changed = true;
      }
      if (base.length > 0) next.push(adapter.withAreas(rule, base));
      continue;
    }
    const extended = hits.map(hit => vertical
      ? { row: range.row, column: hit.column, rows: range.rows, columns: hit.columns }
      : { row: hit.row, column: range.column, rows: hit.rows, columns: range.columns });
    const dedupedBase = subtractExtents(base, extended);
    const updatedAreas = [...dedupedBase, ...extended].slice(0, adapter.maxAreas);
    if (!equalDto(updatedAreas, ruleAreas)) changed = true;
    next.push(adapter.withAreas(rule, updatedAreas));
  }
  return changed ? adapter.finalize(next) : existing;
}

interface PastePlacement {
  readonly from: CellExtent;
  readonly into: CellExtent;
  readonly effRows: number;
  readonly effColumns: number;
  readonly tileRows: number;
  readonly tileColumns: number;
  readonly transpose: boolean;
}

function mapPasteExtent(hit: CellExtent, placement: PastePlacement): readonly CellExtent[] {
  const { from, into, effRows, effColumns, tileRows, tileColumns, transpose } = placement;
  if (!transpose && tileRows * tileColumns > 1 &&
      hit.row === from.row && hit.column === from.column &&
      hit.rows === from.rows && hit.columns === from.columns) {
    return [into];
  }
  const lr = hit.row - from.row;
  const lc = hit.column - from.column;
  const result: CellExtent[] = [];
  for (let tr = 0; tr < tileRows; tr++) {
    for (let tc = 0; tc < tileColumns; tc++) {
      result.push(transpose
        ? {
            row: into.row + tr * effRows + lc,
            column: into.column + tc * effColumns + lr,
            rows: hit.columns,
            columns: hit.rows,
          }
        : {
            row: into.row + tr * effRows + lr,
            column: into.column + tc * effColumns + lc,
            rows: hit.rows,
            columns: hit.columns,
          });
    }
  }
  return result;
}

function updateAreaRulesForPaste<T extends { readonly id: string }>(
  sheets: readonly SheetDocument[],
  sourceSheet: SheetDocument,
  destSheet: SheetDocument,
  placement: PastePlacement,
  dr: number,
  dc: number,
  cut: boolean,
  move: ReferenceMove,
  makeId: () => string,
  adapter: AreaRuleAdapter<T>,
): readonly { readonly sheetId: string; readonly rules: readonly T[] }[] {
  const { from, into } = placement;
  const bySheet = new Map<string, readonly T[]>();
  for (const s of sheets) {
    let rules = adapter.getRules(s) ?? [];
    if (cut && rules.length > 0) {
      rules = rules.map(r => adapter.rewrite(r, src => moveReferences(src, s.name, s.name, move)));
    }
    bySheet.set(s.id, rules);
  }

  const expandHits = (hits: readonly CellExtent[]): readonly CellExtent[] => {
    if (cut && !placement.transpose) {
      return hits.map(h => ({ ...h, row: h.row + dr, column: h.column + dc }));
    }
    return hits.flatMap(h => mapPasteExtent(h, placement));
  };

  const srcRules = bySheet.get(sourceSheet.id) ?? [];
  if (sourceSheet.id === destSheet.id) {
    const next: T[] = [];
    for (const rule of srcRules) {
      const ruleAreas = adapter.getAreas(rule);
      const hits = ruleAreas.flatMap(a => {
        const h = intersectExtent(a, from);
        return h ? [h] : [];
      });
      const base = cut ? subtractExtents(ruleAreas, [from]) : ruleAreas;
      const withoutInto = subtractExtents(base, [into]);
      if (hits.length === 0) {
        if (withoutInto.length > 0) next.push(adapter.withAreas(rule, withoutInto));
        continue;
      }
      const shiftedHits = expandHits(hits);
      const deduped = subtractExtents(withoutInto, shiftedHits);
      const updatedAreas = [...deduped, ...shiftedHits].slice(0, adapter.maxAreas);
      next.push(adapter.withAreas(rule, updatedAreas));
    }
    bySheet.set(destSheet.id, adapter.finalize(next));
  } else {
    const destWithoutInto: T[] = [];
    for (const r of bySheet.get(destSheet.id) ?? []) {
      const remaining = subtractExtents(adapter.getAreas(r), [into]);
      if (remaining.length > 0) destWithoutInto.push(adapter.withAreas(r, remaining));
    }
    const nextSrc: T[] = [];
    const addedToDest: T[] = [];
    for (const rule of srcRules) {
      const ruleAreas = adapter.getAreas(rule);
      const hits = ruleAreas.flatMap(a => {
        const h = intersectExtent(a, from);
        return h ? [h] : [];
      });
      if (cut) {
        const remaining = subtractExtents(ruleAreas, [from]);
        if (remaining.length > 0) nextSrc.push(adapter.withAreas(rule, remaining));
      } else {
        nextSrc.push(rule);
      }
      if (hits.length > 0) {
        const shiftedHits = expandHits(hits).slice(0, adapter.maxAreas);
        const rewritten = adapter.rewrite(
          rule,
          src => cut ? moveReferences(src, sourceSheet.name, destSheet.name, move) : copyReferences(src, dr, dc),
        );
        addedToDest.push(adapter.cloneForPaste(rewritten, makeId(), shiftedHits));
      }
    }
    if (cut) bySheet.set(sourceSheet.id, adapter.finalize(nextSrc));
    bySheet.set(destSheet.id, adapter.finalize([...destWithoutInto, ...addedToDest]));
  }

  const updates: { readonly sheetId: string; readonly rules: readonly T[] }[] = [];
  for (const s of sheets) {
    const next = bySheet.get(s.id) ?? [];
    const prev = adapter.getRules(s) ?? [];
    if (!equalDto(prev, next)) {
      updates.push({ sheetId: s.id, rules: next });
    }
  }
  return updates;
}

function updateConditionalFormatsForFill(
  sheet: SheetDocument,
  range: CellExtent,
  direction: FillDirection,
): readonly ConditionalFormatRule[] | undefined {
  return updateAreaRulesForFill(sheet, range, direction, cfRuleAdapter);
}

function updateConditionalFormatsForPaste(
  sheets: readonly SheetDocument[],
  sourceSheet: SheetDocument,
  destSheet: SheetDocument,
  placement: PastePlacement,
  dr: number,
  dc: number,
  cut: boolean,
  move: ReferenceMove,
  makeId: () => string,
): readonly { readonly sheetId: string; readonly rules: readonly ConditionalFormatRule[] }[] {
  return updateAreaRulesForPaste(sheets, sourceSheet, destSheet, placement, dr, dc, cut, move, makeId, cfRuleAdapter);
}

function updateDataValidationsForFill(
  sheet: SheetDocument,
  range: CellExtent,
  direction: FillDirection,
): readonly DataValidationRule[] | undefined {
  return updateAreaRulesForFill(sheet, range, direction, dvRuleAdapter);
}

function updateDataValidationsForPaste(
  sheets: readonly SheetDocument[],
  sourceSheet: SheetDocument,
  destSheet: SheetDocument,
  placement: PastePlacement,
  dr: number,
  dc: number,
  cut: boolean,
  move: ReferenceMove,
  makeId: () => string,
): readonly { readonly sheetId: string; readonly rules: readonly DataValidationRule[] }[] {
  return updateAreaRulesForPaste(sheets, sourceSheet, destSheet, placement, dr, dc, cut, move, makeId, dvRuleAdapter);
}

function updateSparklineGroupsForFill(
  sheet: SheetDocument,
  range: CellExtent,
  direction: FillDirection,
): readonly SparklineGroup[] | undefined {
  const existing = sheet.sparklineGroups;
  if (!existing || existing.length === 0) return existing;
  const vertical = direction === 'down' || direction === 'up';
  if ((vertical && range.rows <= 1) || (!vertical && range.columns <= 1)) return existing;
  const reverse = direction === 'up' || direction === 'left';
  const sourceEdge: CellExtent =
    direction === 'down' ? { row: range.row, column: range.column, rows: 1, columns: range.columns }
      : direction === 'up' ? { row: range.row + range.rows - 1, column: range.column, rows: 1, columns: range.columns }
      : direction === 'right' ? { row: range.row, column: range.column, rows: range.rows, columns: 1 }
      : { row: range.row, column: range.column + range.columns - 1, rows: range.rows, columns: 1 };
  const fillTarget = subtractExtent(range, sourceEdge)[0];
  if (!fillTarget) return existing;
  const maxDistance = (vertical ? range.rows : range.columns) - 1;

  let changed = false;
  const nextGroups: SparklineGroup[] = [];
  for (const group of existing) {
    const kept: SparklineItem[] = [];
    const sourceHits: SparklineItem[] = [];
    for (const item of group.sparklines) {
      if (extentContainsPoint(fillTarget, item.location)) {
        changed = true;
        continue;
      }
      kept.push(item);
      if (extentContainsPoint(sourceEdge, item.location)) {
        sourceHits.push(item);
      }
    }
    if (sourceHits.length > 0) {
      changed = true;
      for (const srcItem of sourceHits) {
        for (let distance = 1; distance <= maxDistance; distance++) {
          const shift = reverse ? -distance : distance;
          const dr = vertical ? shift : 0;
          const dc = vertical ? 0 : shift;
          kept.push({
            location: { row: srcItem.location.row + dr, column: srcItem.location.column + dc },
            formula: rewriteSparklineFormula(srcItem.formula, src => copyReferences(src, dr, dc)),
          });
        }
      }
    }
    if (kept.length > 0) {
      nextGroups.push(kept.length === group.sparklines.length && sourceHits.length === 0 ? group : { ...group, sparklines: kept });
    }
  }
  return changed ? nextGroups : existing;
}

function updateSparklineGroupsForPaste(
  sheets: readonly SheetDocument[],
  sourceSheet: SheetDocument,
  destSheet: SheetDocument,
  placement: PastePlacement,
  dr: number,
  dc: number,
  cut: boolean,
  move: ReferenceMove,
  makeId: () => string,
): readonly { readonly sheetId: string; readonly groups: readonly SparklineGroup[] }[] {
  const { from, into, effRows, effColumns, tileRows, tileColumns, transpose } = placement;
  const bySheet = new Map<string, readonly SparklineGroup[]>();
  for (const s of sheets) {
    let groups = s.sparklineGroups ?? [];
    if (cut && groups.length > 0) {
      groups = groups.map(g => rewriteSparklineGroupFormulas(g, src => moveReferences(src, s.name, s.name, move)));
    }
    bySheet.set(s.id, groups);
  }

  const srcGroups = bySheet.get(sourceSheet.id) ?? [];
  const addedToDest: SparklineGroup[] = [];
  const nextSrc: SparklineGroup[] = [];
  for (const group of srcGroups) {
    const hits = group.sparklines.filter(item => extentContainsPoint(from, item.location));
    const remaining = cut
      ? group.sparklines.filter(item => !extentContainsPoint(from, item.location))
      : group.sparklines;
    if (remaining.length > 0) {
      nextSrc.push(remaining.length === group.sparklines.length ? group : { ...group, sparklines: remaining });
    }
    if (hits.length > 0) {
      const shiftedItems: SparklineItem[] = [];
      for (let tr = 0; tr < tileRows; tr++) {
        for (let tc = 0; tc < tileColumns; tc++) {
          for (const item of hits) {
            const lr = item.location.row - from.row;
            const lc = item.location.column - from.column;
            const destRow = into.row + tr * effRows + (transpose ? lc : lr);
            const destCol = into.column + tc * effColumns + (transpose ? lr : lc);
            const itemDr = destRow - item.location.row;
            const itemDc = destCol - item.location.column;
            shiftedItems.push({
              location: { row: destRow, column: destCol },
              formula: rewriteSparklineFormula(
                item.formula,
                src => cut ? moveReferences(src, sourceSheet.name, destSheet.name, move) : copyReferences(src, itemDr, itemDc),
              ),
            });
          }
        }
      }
      const rewrittenGroup = rewriteSparklineGroupFormulas(
        group,
        src => cut ? moveReferences(src, sourceSheet.name, destSheet.name, move) : copyReferences(src, dr, dc),
      );
      const reuseId = cut && remaining.length === 0;
      addedToDest.push({
        ...rewrittenGroup,
        id: reuseId ? group.id : makeId(),
        sparklines: shiftedItems,
      });
    }
  }

  if (sourceSheet.id === destSheet.id) {
    const baseAfterCut = cut ? nextSrc : srcGroups;
    const baseWithoutInto = removeSparklinesInExtents(baseAfterCut, [into]) ?? [];
    bySheet.set(destSheet.id, [...baseWithoutInto, ...addedToDest]);
  } else {
    if (cut) bySheet.set(sourceSheet.id, nextSrc);
    const destWithoutInto = removeSparklinesInExtents(bySheet.get(destSheet.id) ?? [], [into]) ?? [];
    bySheet.set(destSheet.id, [...destWithoutInto, ...addedToDest]);
  }

  const updates: { readonly sheetId: string; readonly groups: readonly SparklineGroup[] }[] = [];
  for (const s of sheets) {
    const next = bySheet.get(s.id) ?? [];
    const prev = s.sparklineGroups ?? [];
    if (!equalDto(prev, next)) {
      updates.push({ sheetId: s.id, groups: next });
    }
  }
  return updates;
}

function updateCommentsForPaste(
  sourceSheet: SheetDocument,
  destSheet: SheetDocument,
  placement: PastePlacement,
  copiedComments: readonly CellComment[],
  cut: boolean,
  skippedBlankCoords?: ReadonlySet<number>,
): readonly { readonly sheetId: string; readonly comments: readonly CellComment[] }[] {
  const { from, into, effRows, effColumns, tileRows, tileColumns, transpose } = placement;
  const bySheet = new Map<string, readonly CellComment[]>();
  const srcPrev = sourceSheet.comments ?? [];
  const destPrev = destSheet.comments ?? [];

  if (cut) {
    const srcRemaining = srcPrev.filter(c => !extentContainsCoord(from, c));
    bySheet.set(sourceSheet.id, srcRemaining);
  }
  const baseDest = sourceSheet.id === destSheet.id && cut
    ? bySheet.get(sourceSheet.id) ?? []
    : destPrev;
  const destMap = new Map<number, CellComment>();
  for (const c of baseDest) {
    if (cut && extentContainsCoord(into, c)) continue;
    destMap.set(cellKey(c), c);
  }
  for (let tr = 0; tr < tileRows; tr++) {
    for (let tc = 0; tc < tileColumns; tc++) {
      for (const c of copiedComments) {
        const lr = c.row - from.row;
        const lc = c.column - from.column;
        const row = into.row + tr * effRows + (transpose ? lc : lr);
        const column = into.column + tc * effColumns + (transpose ? lr : lc);
        if (skippedBlankCoords?.has(cellKey({ row, column }))) continue;
        const moved: CellComment = { ...c, row, column };
        destMap.set(cellKey(moved), moved);
      }
    }
  }
  bySheet.set(destSheet.id, sortComments([...destMap.values()]));

  const updates: { readonly sheetId: string; readonly comments: readonly CellComment[] }[] = [];
  for (const sheet of sourceSheet.id === destSheet.id ? [destSheet] : [sourceSheet, destSheet]) {
    const next = bySheet.get(sheet.id);
    if (!next) continue;
    const prev = sheet.comments ?? [];
    if (!equalDto(prev, next)) {
      updates.push({ sheetId: sheet.id, comments: next });
    }
  }
  return updates;
}

function updateHyperlinksForPaste(
  sourceSheet: SheetDocument,
  destSheet: SheetDocument,
  placement: PastePlacement,
  copiedLinks: readonly CellHyperlink[],
  cut: boolean,
  skippedBlankCoords?: ReadonlySet<number>,
): readonly { readonly sheetId: string; readonly hyperlinks: readonly CellHyperlink[] }[] {
  const { from, into, effRows, effColumns, tileRows, tileColumns, transpose } = placement;
  const bySheet = new Map<string, readonly CellHyperlink[]>();
  const srcPrev = sourceSheet.hyperlinks ?? [];
  const destPrev = destSheet.hyperlinks ?? [];

  if (cut) {
    const srcRemaining = srcPrev.filter(link => !extentContainsCoord(from, link));
    bySheet.set(sourceSheet.id, srcRemaining);
  }
  const baseDest = sourceSheet.id === destSheet.id && cut
    ? bySheet.get(sourceSheet.id) ?? []
    : destPrev;
  const destMap = new Map<number, CellHyperlink>();
  for (const link of baseDest) {
    if (cut && extentContainsCoord(into, link)) continue;
    destMap.set(cellKey(link), link);
  }
  for (let tr = 0; tr < tileRows; tr++) {
    for (let tc = 0; tc < tileColumns; tc++) {
      for (const link of copiedLinks) {
        const lr = link.row - from.row;
        const lc = link.column - from.column;
        const row = into.row + tr * effRows + (transpose ? lc : lr);
        const column = into.column + tc * effColumns + (transpose ? lr : lc);
        if (skippedBlankCoords?.has(cellKey({ row, column }))) continue;
        const moved: CellHyperlink = { ...link, row, column };
        destMap.set(cellKey(moved), moved);
      }
    }
  }
  bySheet.set(destSheet.id, sortHyperlinks([...destMap.values()]));

  const updates: { readonly sheetId: string; readonly hyperlinks: readonly CellHyperlink[] }[] = [];
  for (const sheet of sourceSheet.id === destSheet.id ? [destSheet] : [sourceSheet, destSheet]) {
    const next = bySheet.get(sheet.id);
    if (!next) continue;
    const prev = sheet.hyperlinks ?? [];
    if (!equalDto(prev, next)) {
      updates.push({ sheetId: sheet.id, hyperlinks: next });
    }
  }
  return updates;
}

export function commitCseArrayFormula(
  basis: WorkbookSnapshot,
  range: EditRange,
  rawSource: string,
): SetCellsCommand {
  const sheet = checkedSheet(basis, range);
  requireDocument(rangeSpanKind(range) === 'cells', 'Select a bounded cell range for an array formula.');
  requireDocument(range.rows * range.columns <= 100_000, 'Array formula range exceeds 100,000 cells.');
  assertSheetUnlockedForEdit(sheet, range, unlockedRangesForSheet(basis, sheet.id));
  assertNoPartialCseOverlap(sheet, [range]);

  const trimmed = rawSource.trim();
  requireDocument(trimmed.startsWith('=') && trimmed.length >= 2, 'Enter a formula starting with =.');
  requireDocument(!isDataTableSource(trimmed), "Function isn't valid. Use Data → What-If Analysis → Data Table to create a data table.");
  const source = trimmed;

  if (range.rows * range.columns > 1) {
    requireDocument(
      !sheet.merges.some(merge => extentsOverlap(merge, range)),
      'Array formulas are not valid in merged cells.',
    );
    requireDocument(
      !basis.document.names.some(name => name.isTable && !name.area.invalid && name.area.sheetId === sheet.id && extentsOverlap(name.area, range)),
      'Array formulas cannot overlap a table.',
    );
    requireDocument(
      !(basis.document.pivots ?? []).some(pivot => pivot.target.sheetId === sheet.id && pivot.extent && extentsOverlap(pivot.extent, range)),
      'Array formulas cannot overlap a PivotTable.',
    );
    // Reject overlapping other multi-cell CSE blocks not fully covered by `range` (already checked above),
    // and reject overlapping active Python anchors/spills.
    for (const cell of sheet.cells) {
      if (!extentsOverlap({ row: cell.row, column: cell.column, rows: 1, columns: 1 }, range)) continue;
      if (cell.content.kind === 'python' || (cell.spillOwner && cell.spillKind === 'python')) {
        throw new Error('Array formulas cannot overlap a Python cell or spill.');
      }
    }
  }

  const edits: CellEdit[] = [];
  edits.push({
    target: point(sheet.id, range.row, range.column),
    content: { kind: 'formula', source, arrayExtent: { rows: range.rows, columns: range.columns } },
    preserveStyle: true,
    preserveRichText: false,
    resetCache: true,
  });
  for (let r = range.row; r < range.row + range.rows; r++) {
    for (let c = range.column; c < range.column + range.columns; c++) {
      if (r === range.row && c === range.column) continue;
      const existing = findCell(sheet, { row: r, column: c });
      if (existing && (existing.content.kind !== 'blank' || existing.cache !== undefined || existing.spillOwner !== undefined)) {
        edits.push({
          target: point(sheet.id, r, c),
          content: blank,
          preserveStyle: true,
          preserveRichText: false,
          resetCache: true,
        });
      }
    }
  }
  return command('Array Formula', edits);
}

/**
 * Sets a cell's text content and inline rich-text runs in one atomic transaction,
 * normalizing runs against the cell's effective base style.
 */
export function setCellRichText(
  basis: WorkbookSnapshot,
  target: CellReference,
  text: string,
  runs: readonly CellTextRun[] | undefined,
  label = 'Format Text',
): SetCellsCommand {
  const sheet = checkedSheet(basis, { ...target, rows: 1, columns: 1 });
  assertSheetUnlockedForEdit(sheet, { row: target.row, column: target.column, rows: 1, columns: 1 }, unlockedRangesForSheet(basis, sheet.id));
  const existing = findCell(sheet, target);
  const baseStyle = resolvedCellStyle(sheet, target, existing);
  const content: CellContent = text === '' ? blank : { kind: 'text', value: text };
  const normalized = content.kind === 'text' && runs?.length ? normalizeCellTextRuns(runs, baseStyle) : undefined;
  return command(label, [
    {
      target,
      content,
      preserveStyle: true,
      preserveRichText: false,
      ...(normalized !== undefined && { richText: normalized }),
    },
  ]);
}
