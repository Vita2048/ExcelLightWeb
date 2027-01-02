import { displayCellValue } from '../../core/formats/cell-format';
import { columnLetters, quoteSheet } from '../../core/formula-references';
import type { CustomTableStyle } from '../../core/table-style';
import {
  findCell,
  type CellExtent,
  type CellStyle,
  type TableDesign,
  type WorkbookDocument,
} from '../../core/workbook';
import { tableDesign } from '../../core/workbook-names';
import { ordinalNameKey } from '../../core/workbook-validation';
import { writeAutoFilterXml } from './xlsx-autofilter';
import { addXlfnPrefixes, serializeStructuredReferencesForExport } from './xlsx-formulas';
import { writeWorkbookPrintDefinedNameEntries } from './xlsx-page-setup';
import { escapeAttribute, escapeText } from './xlsx-xml';

export const tableRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
export const tableContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';

const spreadsheetNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

export interface ExportedTablePart {
  readonly tableNumber: number;
  readonly path: string;
  readonly xml: string;
  readonly area: CellExtent;
  readonly ownsSheetFilter: boolean;
}

export interface WorkbookTablesExport {
  readonly tablesBySheetIndex: ReadonlyMap<number, readonly ExportedTablePart[]>;
  readonly allTables: readonly ExportedTablePart[];
  readonly hasUnexportableTables: boolean;
}

function mapTableStyleToOoxml(
  style: TableDesign['style'],
  customTableStyles?: readonly CustomTableStyle[],
): string {
  if (style === 'None') return '';
  if (style.startsWith('TableStyle')) return style;
  if (style.startsWith('CustomTableStyle_')) {
    return customTableStyles?.find(s => s.id === style)?.name ?? 'TableStyleMedium2';
  }
  return 'TableStyleMedium2';
}

function formatExtentRef(area: CellExtent): string {
  const start = `${columnLetters(area.column)}${area.row}`;
  const end = `${columnLetters(area.column + area.columns - 1)}${area.row + area.rows - 1}`;
  return `${start}:${end}`;
}

function cellHeaderText(
  cell: ReturnType<typeof findCell>,
): string | undefined {
  if (!cell) return undefined;
  const value = displayCellValue(cell, false);
  if (!value) return undefined;
  switch (value.kind) {
    case 'text': return value.value.trim().length > 0 ? value.value : undefined;
    case 'number': return String(value.value);
    case 'boolean': return value.value ? 'TRUE' : 'FALSE';
    case 'error': return value.value;
    case 'blank': return undefined;
  }
}

function encodeOoxmlTableColumnName(value: string): string {
  return value.replace(/\r/g, '_x000d_').replace(/\n/g, '_x000a_');
}

/** Converts spill-range `#` references outside string literals/quoted sheet names to `_xlfn.ANCHORARRAY(...)`. */
function convertSpillRefsToAnchorArray(source: string): string {
  const refPattern = /(?:'(?:''|[^'])+'!|[A-Za-z_][A-Za-z0-9_.]*!)?\$?[A-Za-z]{1,3}\$?[1-9][0-9]*#/gu;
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
    refPattern.lastIndex = i;
    const match = refPattern.exec(source);
    if (match && match.index === i) {
      const prev = i > 0 ? source[i - 1]! : '';
      if (!/[A-Za-z0-9_.']/u.test(prev) || match[0].startsWith("'")) {
        const inner = match[0].slice(0, -1);
        out += `_xlfn.ANCHORARRAY(${inner})`;
        i += match[0].length;
        continue;
      }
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
    out += ch;
    i++;
  }
  return out;
}

const totalsRowSubtotalFunctions: Readonly<Record<number, string>> = {
  101: 'average',
  102: 'countNums',
  103: 'count',
  104: 'max',
  105: 'min',
  107: 'stdDev',
  109: 'sum',
  110: 'var',
};

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function buildTableColumnTotalsXml(
  ooxmlFormula: string,
  tableName: string,
  colName: string,
): { readonly attr: string; readonly child: string } {
  const escapedCol = escapeRegExp(colName.replaceAll(']', ']]'));
  const escapedTable = escapeRegExp(tableName);
  const structuredMatch = /^SUBTOTAL\(\s*(\d+)\s*,\s*(?:([A-Za-z_][A-Za-z0-9_.]*)\[([^\]]+)\]|\[([^\]]+)\])\s*\)$/iu.exec(ooxmlFormula.trim());
  if (structuredMatch) {
    const code = Number(structuredMatch[1]);
    const refTable = structuredMatch[2];
    const refCol = (structuredMatch[3] ?? structuredMatch[4] ?? '').replaceAll(']]', ']');
    const fnName = totalsRowSubtotalFunctions[code];
    const tableMatches = !refTable || new RegExp(`^${escapedTable}$`, 'iu').test(refTable);
    const colMatches = new RegExp(`^${escapedCol}$`, 'iu').test(refCol) || refCol === colName;
    if (fnName && tableMatches && colMatches) {
      return { attr: ` totalsRowFunction="${fnName}"`, child: '' };
    }
  }
  return {
    attr: ' totalsRowFunction="custom"',
    child: `<totalsRowFormula>${escapeText(ooxmlFormula)}</totalsRowFormula>`,
  };
}

export function buildWorkbookTablesExport(
  document: WorkbookDocument,
  dxfIndexOf: (style: CellStyle) => number,
): WorkbookTablesExport {
  const sheetIndexById = new Map(document.sheets.map((sheet, index) => [sheet.id, index]));
  const allTableEntries = document.names.filter(entry => entry.isTable);
  const tablesBySheetIndex = new Map<number, ExportedTablePart[]>();
  const allTables: ExportedTablePart[] = [];
  let hasUnexportableTables = false;
  let nextTableNumber = 1;

  for (const entry of document.names) {
    if (!entry.isTable) continue;
    const sheetIndex = sheetIndexById.get(entry.area.sheetId);
    if (entry.area.invalid || sheetIndex === undefined) {
      hasUnexportableTables = true;
      continue;
    }
    const sheet = document.sheets[sheetIndex]!;
    const area: CellExtent = {
      row: entry.area.row,
      column: entry.area.column,
      rows: entry.area.rows,
      columns: entry.area.columns,
    };
    const design = tableDesign(entry);
    const tableNumber = nextTableNumber++;
    const path = `xl/tables/table${tableNumber}.xml`;
    const ref = formatExtentRef(area);

    const usedColKeys = new Set<string>();
    const columnEls: string[] = [];
    const totalRowIndex = area.row + area.rows - 1;
    for (let i = 0; i < area.columns; i++) {
      const rawName = design.headerRow
        ? (cellHeaderText(findCell(sheet, { row: area.row, column: area.column + i }))
            ?? entry.headerLabels?.[i]
            ?? `Column${i + 1}`)
        : (entry.headerLabels?.[i] ?? `Column${i + 1}`);
      let colName = rawName.trim().length > 0 ? rawName : `Column${i + 1}`;
      if (usedColKeys.has(ordinalNameKey(colName))) {
        let suffix = 2;
        while (usedColKeys.has(ordinalNameKey(`${colName}${suffix}`))) suffix++;
        colName = `${colName}${suffix}`;
      }
      usedColKeys.add(ordinalNameKey(colName));

      let totalsAttr = '';
      let totalsChild = '';
      if (design.totalRow) {
        const totalCell = findCell(sheet, { row: totalRowIndex, column: area.column + i });
        if (totalCell?.content.kind === 'formula') {
          const rawFormula = totalCell.content.source.startsWith('=')
            ? totalCell.content.source.slice(1)
            : totalCell.content.source;
          const ooxmlFormula = addXlfnPrefixes(
            serializeStructuredReferencesForExport(rawFormula, allTableEntries, sheet.id, totalRowIndex, area.column + i),
          );
          const built = buildTableColumnTotalsXml(ooxmlFormula, entry.name, colName);
          totalsAttr = built.attr;
          totalsChild = built.child;
        } else if (totalCell?.content.kind === 'text' && totalCell.content.value.length > 0) {
          totalsAttr = ` totalsRowLabel="${escapeAttribute(totalCell.content.value)}"`;
        }
      }

      const encodedColName = encodeOoxmlTableColumnName(colName);
      if (totalsChild) {
        columnEls.push(`<tableColumn id="${i + 1}" name="${escapeAttribute(encodedColName)}"${totalsAttr}>${totalsChild}</tableColumn>`);
      } else {
        columnEls.push(`<tableColumn id="${i + 1}" name="${escapeAttribute(encodedColName)}"${totalsAttr}/>`);
      }
    }
    const tableColumnsXml = `<tableColumns count="${area.columns}">${columnEls.join('')}</tableColumns>`;

    let autoFilterXml = '';
    let ownsSheetFilter = false;
    if (design.headerRow && design.filterButton) {
      const filterRows = Math.max(1, area.rows - (design.totalRow ? 1 : 0));
      const filterArea: CellExtent = {
        row: area.row,
        column: area.column,
        rows: filterRows,
        columns: area.columns,
      };
      if (
        sheet.filter &&
        sheet.filter.row === area.row &&
        sheet.filter.column === area.column &&
        sheet.filter.columns === area.columns
      ) {
        autoFilterXml = writeAutoFilterXml(
          { ...sheet.filter, rows: filterRows },
          !!sheet.sortState?.caseSensitive,
          dxfIndexOf,
        );
        ownsSheetFilter = true;
      } else {
        autoFilterXml = `<autoFilter ref="${formatExtentRef(filterArea)}"/>`;
      }
    }

    const ooxmlStyle = mapTableStyleToOoxml(design.style, document.customTableStyles);
    const tableStyleInfoXml =
      '<tableStyleInfo' +
      (ooxmlStyle ? ` name="${escapeAttribute(ooxmlStyle)}"` : '') +
      ` showFirstColumn="${design.firstColumn ? '1' : '0'}"` +
      ` showLastColumn="${design.lastColumn ? '1' : '0'}"` +
      ` showRowStripes="${design.bandedRows ? '1' : '0'}"` +
      ` showColumnStripes="${design.bandedColumns ? '1' : '0'}"/>`;

    const xml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<table xmlns="${spreadsheetNamespace}" id="${tableNumber}"` +
      ` name="${escapeAttribute(entry.name)}" displayName="${escapeAttribute(entry.name)}"` +
      ` ref="${ref}"` +
      (!design.headerRow ? ' headerRowCount="0"' : '') +
      (design.totalRow ? ' totalsRowCount="1"' : ' totalsRowShown="0"') +
      `>${autoFilterXml}${tableColumnsXml}${tableStyleInfoXml}</table>`;

    const exported: ExportedTablePart = { tableNumber, path, xml, area, ownsSheetFilter };
    allTables.push(exported);
    const list = tablesBySheetIndex.get(sheetIndex);
    if (list) list.push(exported);
    else tablesBySheetIndex.set(sheetIndex, [exported]);
  }

  return { tablesBySheetIndex, allTables, hasUnexportableTables };
}

export function hasUnexportableDefinedNames(document: WorkbookDocument): boolean {
  const sheetIds = new Set(document.sheets.map(sheet => sheet.id));
  for (const entry of document.names) {
    if (entry.isTable) continue;
    if (entry.scopeSheetId !== undefined && !sheetIds.has(entry.scopeSheetId)) return true;
  }
  return false;
}

export function writeWorkbookDefinedNamesXml(
  document: WorkbookDocument,
  extraCacheNames?: readonly string[],
): string {
  const sheetIndexById = new Map(document.sheets.map((sheet, index) => [sheet.id, index]));
  const sheetById = new Map(document.sheets.map(sheet => [sheet.id, sheet]));
  const entries: string[] = [...writeWorkbookPrintDefinedNameEntries(document)];
  const seenGlobalNames = new Set<string>();

  for (const entry of document.names) {
    if (entry.isTable) continue;
    let localSheetId: number | undefined;
    if (entry.scopeSheetId !== undefined) {
      const idx = sheetIndexById.get(entry.scopeSheetId);
      if (idx === undefined) continue;
      localSheetId = idx;
    }

    let body: string;
    if (entry.formula !== undefined) {
      const stripped = entry.formula.startsWith('=') ? entry.formula.slice(1) : entry.formula;
      body = addXlfnPrefixes(convertSpillRefsToAnchorArray(stripped));
    } else if (entry.area.invalid) {
      body = '#REF!';
    } else {
      const targetSheet = sheetById.get(entry.area.sheetId);
      if (!targetSheet) continue;
      const start = `$${columnLetters(entry.area.column)}$${entry.area.row}`;
      const ref = entry.area.rows <= 1 && entry.area.columns <= 1
        ? start
        : `${start}:$${columnLetters(entry.area.column + entry.area.columns - 1)}$${entry.area.row + entry.area.rows - 1}`;
      body = `${quoteSheet(targetSheet.name)}${ref}`;
    }

    const localAttr = localSheetId !== undefined ? ` localSheetId="${localSheetId}"` : '';
    const commentAttr = entry.comment !== undefined ? ` comment="${escapeAttribute(entry.comment)}"` : '';
    if (localSheetId === undefined) seenGlobalNames.add(entry.name.toUpperCase());
    entries.push(
      `<definedName name="${escapeAttribute(entry.name)}"${localAttr}${commentAttr}>${escapeText(body)}</definedName>`,
    );
  }

  for (const cacheName of extraCacheNames ?? []) {
    if (!cacheName || seenGlobalNames.has(cacheName.toUpperCase())) continue;
    seenGlobalNames.add(cacheName.toUpperCase());
    entries.push(`<definedName name="${escapeAttribute(cacheName)}">#N/A</definedName>`);
  }

  return entries.length > 0 ? `<definedNames>${entries.join('')}</definedNames>` : '';
}
