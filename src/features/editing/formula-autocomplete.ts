import { nativeFunctions } from '../../calculation/formula-functions';
import { escapeStructuredColumn, formulaAddress } from '../../core/formula-references';
import type { WorkbookDocument, WorkbookName } from '../../core/workbook';
import { lastColumn, lastRow, tableAt, tableColumnLabels, tablesOnSheet } from '../../core/workbook-names';
import { functionDescription } from '../formulas/function-library';

export type AutoCompleteKind = 'function' | 'name' | 'table' | 'column' | 'specifier';

export interface AutoCompleteItem {
  readonly kind: AutoCompleteKind;
  readonly label: string;
  readonly insertText: string;
  readonly description?: string;
}

export interface AutoCompleteResult {
  readonly replaceStart: number;
  readonly replaceEnd: number;
  readonly items: readonly AutoCompleteItem[];
}

const structuredSpecifiers: readonly { readonly label: string; readonly description: string }[] = [
  { label: '#All', description: 'The entire table, including headers, data, and totals.' },
  { label: '#Data', description: 'Just the data rows of the table.' },
  { label: '#Headers', description: 'Just the header row of the table.' },
  { label: '#Totals', description: 'Just the total row of the table.' },
  { label: '#This Row', description: 'Just the cells in the same row as the formula.' },
];

function isInsideQuotes(source: string, caret: number): boolean {
  let inDouble = false;
  let inSingle = false;
  let bracketDepth = 0;
  for (let i = 1; i < caret; i++) {
    const ch = source[i]!;
    if (inDouble) {
      if (ch === '"' && source[i + 1] === '"') i++;
      else if (ch === '"') inDouble = false;
    } else if (inSingle) {
      if (ch === "'" && source[i + 1] === "'") i++;
      else if (ch === "'") inSingle = false;
    } else if (ch === '"') {
      inDouble = true;
    } else if (ch === "'" && bracketDepth === 0) {
      inSingle = true;
    } else if (ch === '[') {
      bracketDepth++;
    } else if (ch === ']' && bracketDepth > 0) {
      bracketDepth--;
    }
  }
  return inDouble || inSingle;
}

function formatNameRange(document: WorkbookDocument, entry: WorkbookName): string {
  const sheetName = document.sheets.find(s => s.id === entry.area.sheetId)?.name ?? '';
  const start = formulaAddress({ row: entry.area.row, column: entry.area.column });
  const endRow = lastRow(entry.area);
  const endCol = lastColumn(entry.area);
  const ref = entry.area.rows === 1 && entry.area.columns === 1
    ? start
    : `${start}:${formulaAddress({ row: endRow, column: endCol })}`;
  return sheetName ? `${sheetName}!${ref}` : ref;
}

function tableItemInsertText(
  label: string,
  kind: 'column' | 'specifier',
  hasAt: boolean,
  hasInnerBracket: boolean,
  nextChar: string | undefined,
): string {
  const escaped = kind === 'specifier' ? label : escapeStructuredColumn(label);
  const needsInnerWrap = hasAt && /[\s[\]#@',:]/u.test(label);
  const suffix = nextChar === ']' ? '' : hasInnerBracket ? ']]' : ']';
  return needsInnerWrap ? `[${escaped}]${suffix}` : `${escaped}${suffix}`;
}

export function formulaAutoComplete(
  source: string,
  caret: number,
  document: WorkbookDocument,
  targetLocation?: { readonly sheetId: string; readonly row: number; readonly column: number },
): AutoCompleteResult | undefined {
  if (!source.startsWith('=') || caret <= 1 || caret > source.length) return undefined;
  if (isInsideQuotes(source, caret)) return undefined;

  const beforeCaret = source.slice(0, caret);
  const nextChar = source[caret];

  // 1. Inside a structured table reference bracket: Table[...] or Table[@...] or implicit [...]
  const explicitTableMatch = /([\p{L}_][\p{L}\p{N}_.]*)\[(?:(@)|(?:\[[^\]]*\]\s*,\s*)*(\[))?([^[\],:"]*)$/u.exec(beforeCaret);
  let matchedTable: WorkbookName | undefined;
  let tablePrefix = '';
  let hasAt = false;
  let hasInnerBracket = false;
  if (explicitTableMatch) {
    const tableNameUpper = explicitTableMatch[1]!.toUpperCase();
    matchedTable = document.names.find(n => n.isTable && !n.area.invalid && n.name.toUpperCase() === tableNameUpper);
    if (matchedTable) {
      hasAt = explicitTableMatch[2] === '@';
      hasInnerBracket = explicitTableMatch[3] === '[';
      tablePrefix = explicitTableMatch[4] ?? '';
    }
  } else if (targetLocation) {
    const implicitMatch = /(?:^|[=+\-*/^&<>,;(\s])\[(?:(@)|(?:\[[^\]]*\]\s*,\s*)*(\[))?([^[\],:"]*)$/u.exec(beforeCaret);
    if (implicitMatch) {
      matchedTable = tableAt(tablesOnSheet(document, targetLocation.sheetId), targetLocation);
      if (matchedTable) {
        hasAt = implicitMatch[1] === '@';
        hasInnerBracket = implicitMatch[2] === '[';
        tablePrefix = implicitMatch[3] ?? '';
      }
    }
  }

  if (matchedTable) {
    const prefixUpper = tablePrefix.toUpperCase();
    const items: AutoCompleteItem[] = [];
    for (const col of tableColumnLabels(document, matchedTable)) {
      if (!col || !col.toUpperCase().startsWith(prefixUpper)) continue;
      items.push({
        kind: 'column',
        label: col,
        insertText: tableItemInsertText(col, 'column', hasAt, hasInnerBracket, nextChar),
        description: `Column in ${matchedTable.name}`,
      });
    }
    if (!hasAt) {
      for (const spec of structuredSpecifiers) {
        if (!spec.label.toUpperCase().startsWith(prefixUpper)) continue;
        items.push({
          kind: 'specifier',
          label: spec.label,
          insertText: tableItemInsertText(spec.label, 'specifier', false, hasInnerBracket, nextChar),
          description: spec.description,
        });
      }
    }
    if (items.length === 0) return undefined;
    return {
      replaceStart: caret - tablePrefix.length,
      replaceEnd: caret,
      items,
    };
  }

  // 2. General formula identifier: functions, named ranges, tables
  if (nextChar !== undefined && /[\p{L}\p{N}_.(]/u.test(nextChar)) return undefined;
  const idMatch = /(?:^|[=+\-*/^&<>:;,(\s{])([\p{L}_][\p{L}\p{N}_.]*)$/u.exec(beforeCaret);
  if (!idMatch) return undefined;
  const prefix = idMatch[1]!;
  const prefixUpper = prefix.toUpperCase();

  const items: AutoCompleteItem[] = [];
  for (const fn of nativeFunctions) {
    if (fn.startsWith(prefixUpper)) {
      items.push({
        kind: 'function',
        label: fn,
        insertText: `${fn}(`,
        description: functionDescription(fn),
      });
    }
  }
  const seenNames = new Set<string>();
  const scopedFirst = [
    ...document.names.filter(e => e.scopeSheetId !== undefined && e.scopeSheetId === targetLocation?.sheetId),
    ...document.names.filter(e => e.scopeSheetId === undefined),
  ];
  for (const entry of scopedFirst) {
    if (entry.area.invalid) continue;
    const upper = entry.name.toUpperCase();
    if (seenNames.has(upper)) continue;
    if (upper.startsWith(prefixUpper)) {
      seenNames.add(upper);
      const rangeText = formatNameRange(document, entry);
      items.push({
        kind: entry.isTable ? 'table' : 'name',
        label: entry.name,
        insertText: entry.name,
        description: entry.isTable ? `Table (${rangeText})` : `Named range (${rangeText})`,
      });
    }
  }
  if (items.length === 0) return undefined;
  items.sort((a, b) => {
    const au = a.label.toUpperCase();
    const bu = b.label.toUpperCase();
    return au < bu ? -1 : au > bu ? 1 : 0;
  });
  return {
    replaceStart: caret - prefix.length,
    replaceEnd: caret,
    items,
  };
}

export function applyAutoComplete(
  source: string,
  result: AutoCompleteResult,
  item: AutoCompleteItem,
): { readonly text: string; readonly caret: number } {
  const before = source.slice(0, result.replaceStart);
  const after = source.slice(result.replaceEnd);
  const text = before + item.insertText + after;
  return { text, caret: result.replaceStart + item.insertText.length };
}
