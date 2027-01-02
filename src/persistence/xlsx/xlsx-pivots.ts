import { displayCellValue } from '../../core/formats/cell-format';
import { columnLetters } from '../../core/formula-references';
import type { CustomTableStyle } from '../../core/table-style';
import { dateMatchesTimelineRange, isDateNumberFormat, isoDateToExcelSerial, parsePivotDateValue } from '../../core/timeline';
import {
  defaultPivotValueLabel,
  type PivotAggregation,
  type PivotShowValuesAs,
  type PivotStyleId,
  type PivotTableDocument,
} from '../../core/pivot';
import {
  findCell,
  type CellExtent,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
} from '../../core/workbook';
import { tableDesign } from '../../core/workbook-names';
import { escapeAttribute } from './xlsx-xml';

export const pivotTableRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable';
export const pivotCacheDefRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition';
export const pivotCacheRecordsRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords';
export const pivotTableContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml';
export const pivotCacheDefContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml';
export const pivotCacheRecordsContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml';

const spreadsheetNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const relationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRelationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';

export interface ExportedPivotPart {
  readonly pivotId: DocumentId;
  readonly pivotNumber: number;
  readonly cacheId: number;
  readonly sharedItemsByField: ReadonlyMap<string, readonly string[]>;
  readonly targetSheetIndex: number;
  readonly pivotPath: string;
  readonly pivotXml: string;
  readonly pivotRelsPath: string;
  readonly pivotRelsXml: string;
  readonly cacheDefPath: string;
  readonly cacheDefXml: string;
  readonly cacheDefRelsPath: string;
  readonly cacheDefRelsXml: string;
  readonly cacheRecordsPath: string;
  readonly cacheRecordsXml: string;
}

export interface WorkbookPivotsExport {
  readonly pivotsBySheetIndex: ReadonlyMap<number, readonly ExportedPivotPart[]>;
  readonly allPivots: readonly ExportedPivotPart[];
  readonly hasUnexportablePivots: boolean;
  readonly timelineFilterIdByTimelineId: ReadonlyMap<DocumentId, number>;
}

function toOoxmlPivotStyleName(
  style: PivotStyleId,
  customTableStyles?: readonly CustomTableStyle[],
  customPivotStyles?: readonly import('../../core/pivot-style').CustomPivotStyle[],
): string | undefined {
  if (style === 'None') return undefined;
  if (/^PivotStyle(Light|Medium|Dark)\d+$/u.test(style)) return style;
  if (style.startsWith('CustomPivotStyle_')) {
    return customPivotStyles?.find(s => s.id === style)?.name ?? 'PivotStyleMedium16';
  }
  if (style.startsWith('CustomTableStyle_')) {
    return customTableStyles?.find(s => s.id === style)?.name ?? 'PivotStyleMedium16';
  }
  const match = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(style);
  if (match) return `PivotStyle${match[1]}${match[2]}`;
  return 'PivotStyleMedium16';
}

const ooxmlAggregationMap: Readonly<Record<PivotAggregation, string>> = {
  sum: 'sum',
  count: 'count',
  average: 'average',
  max: 'max',
  min: 'min',
  product: 'product',
  countNumbers: 'countNums',
  stdDev: 'stdDev',
  stdDevp: 'stdDevp',
  var: 'var',
  varp: 'varp',
};

const ooxmlShowAsMap: Readonly<Record<PivotShowValuesAs, string | undefined>> = {
  none: undefined,
  percentOfGrandTotal: 'percentOfTotal',
  percentOfColumnTotal: 'percentOfCol',
  percentOfRowTotal: 'percentOfRow',
  percentOfParentRowTotal: 'percentOfParentRow',
  percentOfParentColumnTotal: 'percentOfParentCol',
  percentOf: 'percent',
  differenceFrom: 'difference',
  percentDifferenceFrom: 'percentDiff',
  runningTotalIn: 'runTotal',
  rankAscending: 'rankAscending',
  rankDescending: 'rankDescending',
  index: 'index',
};

function formatRef(area: CellExtent): string {
  const start = `${columnLetters(area.column)}${area.row}`;
  const end = `${columnLetters(area.column + area.columns - 1)}${area.row + area.rows - 1}`;
  return `${start}:${end}`;
}

type SharedItemValue =
  | { readonly kind: 'blank' }
  | { readonly kind: 'string'; readonly value: string }
  | { readonly kind: 'number'; readonly value: number }
  | { readonly kind: 'boolean'; readonly value: boolean };

function sharedItemKey(item: SharedItemValue): string {
  switch (item.kind) {
    case 'blank': return '(blank)';
    case 'string': return item.value === '' ? '(blank)' : item.value;
    case 'number': return String(item.value);
    case 'boolean': return item.value ? 'TRUE' : 'FALSE';
  }
}

function serializeSharedItem(item: SharedItemValue): string {
  switch (item.kind) {
    case 'blank': return '<m/>';
    case 'string': return item.value === '' ? '<m/>' : `<s v="${escapeAttribute(item.value)}"/>`;
    case 'number': return `<n v="${item.value}"/>`;
    case 'boolean': return `<b v="${item.value ? '1' : '0'}"/>`;
  }
}

function readCellSharedValue(sheet: SheetDocument, row: number, column: number): SharedItemValue {
  const cell = findCell(sheet, { row, column });
  if (!cell) return { kind: 'blank' };
  const val = displayCellValue(cell, false);
  if (!val || val.kind === 'blank' || val.kind === 'formula' || val.kind === 'python') {
    return { kind: 'blank' };
  }
  switch (val.kind) {
    case 'number': return Number.isFinite(val.value) ? { kind: 'number', value: val.value } : { kind: 'blank' };
    case 'boolean': return { kind: 'boolean', value: val.value };
    case 'text': return val.value === '' ? { kind: 'blank' } : { kind: 'string', value: val.value };
    case 'error': return { kind: 'string', value: val.value };
  }
}

interface ResolvedPivotSource {
  readonly sheet: SheetDocument;
  readonly dataArea: CellExtent;
  readonly headers: readonly string[];
  readonly cacheSourceXml: string;
  readonly consolidationRows?: readonly (readonly SharedItemValue[])[];
}

function resolvePivotSource(document: WorkbookDocument, pivot: PivotTableDocument): ResolvedPivotSource | undefined {
  if (pivot.source.kind === 'consolidation') {
    const validSets = pivot.source.rangeSets.filter(rs => !rs.area.invalid && rs.area.rows >= 2 && rs.area.columns >= 2);
    if (validSets.length === 0) return undefined;
    const firstSheet = document.sheets.find(s => s.id === validSets[0]!.area.sheetId);
    if (!firstSheet) return undefined;
    const pageCount = Math.max(
      pivot.source.pageFieldNames?.length ?? 0,
      ...validSets.map(rs => rs.pageItems?.length ?? 0),
    );
    const sourceObj = pivot.source;
    const pageFieldNames = Array.from({ length: pageCount }, (_, i) => sourceObj.pageFieldNames?.[i] ?? `Page${i + 1}`);
    const pageLists: string[][] = Array.from({ length: pageCount }, () => []);
    const pageIndexMaps: Map<string, number>[] = Array.from({ length: pageCount }, () => new Map());
    const rangeSetXmlParts: string[] = [];
    const consolidationRows: SharedItemValue[][] = [];

    for (let rsIdx = 0; rsIdx < validSets.length; rsIdx++) {
      const rs = validSets[rsIdx]!;
      const srcSheet = document.sheets.find(s => s.id === rs.area.sheetId);
      if (!srcSheet) continue;
      const idxAttrs: string[] = [];
      const pageVals: SharedItemValue[] = [];
      for (let p = 0; p < pageCount; p++) {
        const label = rs.pageItems?.[p] ?? `Item${rsIdx + 1}`;
        let pIdx = pageIndexMaps[p]!.get(label);
        if (pIdx === undefined) {
          pIdx = pageLists[p]!.length;
          pageLists[p]!.push(label);
          pageIndexMaps[p]!.set(label, pIdx);
        }
        idxAttrs.push(`i${p + 1}="${pIdx}"`);
        pageVals.push({ kind: 'string', value: label });
      }
      const ref = formatRef({ row: rs.area.row, column: rs.area.column, rows: rs.area.rows, columns: rs.area.columns });
      const attrPrefix = idxAttrs.length > 0 ? `${idxAttrs.join(' ')} ` : '';
      rangeSetXmlParts.push(`<rangeSet ${attrPrefix}ref="${ref}" sheet="${escapeAttribute(srcSheet.name)}"/>`);

      const colHeaders: string[] = [];
      for (let c = 1; c < rs.area.columns; c++) {
        const hv = readCellSharedValue(srcSheet, rs.area.row, rs.area.column + c);
        const label = sharedItemKey(hv);
        colHeaders.push(label === '(blank)' ? `Column${c}` : label);
      }
      for (let r = 1; r < rs.area.rows; r++) {
        const rowVal = readCellSharedValue(srcSheet, rs.area.row + r, rs.area.column);
        for (let c = 1; c < rs.area.columns; c++) {
          const val = readCellSharedValue(srcSheet, rs.area.row + r, rs.area.column + c);
          if (rowVal.kind === 'blank' && val.kind === 'blank') continue;
          consolidationRows.push([
            rowVal,
            { kind: 'string', value: colHeaders[c - 1]! },
            val,
            ...pageVals,
          ]);
        }
      }
    }
    const pagesXml = pageLists.length > 0
      ? `<pages count="${pageLists.length}">${pageLists.map(list =>
        `<page count="${list.length}">${list.map(name => `<pageItem name="${escapeAttribute(name)}"/>`).join('')}</page>`,
      ).join('')}</pages>`
      : '';
    return {
      sheet: firstSheet,
      dataArea: { row: 1, column: 1, rows: consolidationRows.length, columns: 3 + pageCount },
      headers: ['Row', 'Column', 'Value', ...pageFieldNames],
      cacheSourceXml: `<cacheSource type="consolidation"><consolidation>${pagesXml}<rangeSets count="${rangeSetXmlParts.length}">${rangeSetXmlParts.join('')}</rangeSets></consolidation></cacheSource>`,
      consolidationRows,
    };
  }

  if (pivot.source.kind === 'table') {
    const tableId = pivot.source.tableId;
    const table = document.names.find(n => n.isTable && n.id === tableId);
    if (!table || table.area.invalid) return undefined;
    const sheet = document.sheets.find(s => s.id === table.area.sheetId);
    if (!sheet) return undefined;
    const design = tableDesign(table);
    const dataStartRow = table.area.row + (design.headerRow ? 1 : 0);
    const dataEndRow = table.area.row + table.area.rows - 1 - (design.totalRow ? 1 : 0);
    if (dataEndRow < dataStartRow || table.area.columns < 1) return undefined;
    const headers: string[] = [];
    for (let i = 0; i < table.area.columns; i++) {
      if (design.headerRow) {
        const hv = readCellSharedValue(sheet, table.area.row, table.area.column + i);
        const label = sharedItemKey(hv);
        headers.push(label === '(blank)' ? (table.headerLabels?.[i] ?? `Column${i + 1}`) : label);
      } else {
        headers.push(table.headerLabels?.[i] ?? `Column${i + 1}`);
      }
    }
    return {
      sheet,
      dataArea: {
        row: dataStartRow,
        column: table.area.column,
        rows: dataEndRow - dataStartRow + 1,
        columns: table.area.columns,
      },
      headers,
      cacheSourceXml: `<cacheSource type="worksheet"><worksheetSource name="${escapeAttribute(table.name)}"/></cacheSource>`,
    };
  }

  const area = pivot.source.area;
  if (area.invalid || area.rows < 2 || area.columns < 1) return undefined;
  const sheet = document.sheets.find(s => s.id === area.sheetId);
  if (!sheet) return undefined;
  const headers: string[] = [];
  for (let i = 0; i < area.columns; i++) {
    const hv = readCellSharedValue(sheet, area.row, area.column + i);
    const label = sharedItemKey(hv);
    headers.push(label === '(blank)' ? `Column${i + 1}` : label);
  }
  const fullRef = formatRef({ row: area.row, column: area.column, rows: area.rows, columns: area.columns });
  return {
    sheet,
    dataArea: {
      row: area.row + 1,
      column: area.column,
      rows: area.rows - 1,
      columns: area.columns,
    },
    headers,
    cacheSourceXml: `<cacheSource type="worksheet"><worksheetSource ref="${fullRef}" sheet="${escapeAttribute(sheet.name)}"/></cacheSource>`,
  };
}

export function hasUnexportablePivots(document: WorkbookDocument): boolean {
  const pivots = document.pivots ?? [];
  if (pivots.length === 0) return false;
  const sheetIds = new Set(document.sheets.map(s => s.id));
  for (const pivot of pivots) {
    if (!sheetIds.has(pivot.target.sheetId)) return true;
    if (!resolvePivotSource(document, pivot)) return true;
  }
  return false;
}

export function buildWorkbookPivotsExport(
  document: WorkbookDocument,
  numberFormatIdOf: (format: string | undefined) => number,
): WorkbookPivotsExport {
  const pivots = document.pivots ?? [];
  if (pivots.length === 0) {
    return { pivotsBySheetIndex: new Map(), allPivots: [], hasUnexportablePivots: false, timelineFilterIdByTimelineId: new Map() };
  }

  const sheetIndexById = new Map(document.sheets.map((s, idx) => [s.id, idx]));
  const pivotsBySheetIndex = new Map<number, ExportedPivotPart[]>();
  const allPivots: ExportedPivotPart[] = [];
  const timelineFilterIdByTimelineId = new Map<DocumentId, number>();
  let hasUnexportable = false;
  let nextPivotNumber = 1;

  for (const pivot of pivots) {
    const targetSheetIndex = sheetIndexById.get(pivot.target.sheetId);
    const resolved = resolvePivotSource(document, pivot);
    if (targetSheetIndex === undefined || !resolved) {
      hasUnexportable = true;
      continue;
    }

    const pivotNumber = nextPivotNumber++;
    const cacheId = pivotNumber;
    const pivotPath = `xl/pivotTables/pivotTable${pivotNumber}.xml`;
    const pivotRelsPath = `xl/pivotTables/_rels/pivotTable${pivotNumber}.xml.rels`;
    const cacheDefPath = `xl/pivotCache/pivotCacheDefinition${pivotNumber}.xml`;
    const cacheDefRelsPath = `xl/pivotCache/_rels/pivotCacheDefinition${pivotNumber}.xml.rels`;
    const cacheRecordsPath = `xl/pivotCache/pivotCacheRecords${pivotNumber}.xml`;

    const fieldCount = resolved.headers.length;
    const fieldIndexByName = new Map(resolved.headers.map((name, idx) => [name, idx]));

    const rowAxisSet = new Set(pivot.rows.map(r => r.fieldName));
    const colAxisSet = new Set(pivot.columns.map(c => c.fieldName));
    const filterSet = new Set(pivot.filters.map(f => f.fieldName));
    const dataFieldSet = new Set(pivot.values.map(v => v.fieldName));

    const hiddenItemsByField = new Map<string, Set<string>>();
    const addHidden = (fieldName: string, items: readonly string[] | undefined) => {
      if (!items?.length) return;
      let set = hiddenItemsByField.get(fieldName);
      if (!set) { set = new Set(); hiddenItemsByField.set(fieldName, set); }
      for (const item of items) set.add(item);
    };
    for (const r of pivot.rows) addHidden(r.fieldName, r.hiddenItems);
    for (const c of pivot.columns) addHidden(c.fieldName, c.hiddenItems);
    for (const f of pivot.filters) addHidden(f.fieldName, f.hiddenItems);

    const recordCount = resolved.consolidationRows ? resolved.consolidationRows.length : resolved.dataArea.rows;
    const fieldSharedItems: SharedItemValue[][] = Array.from({ length: fieldCount }, () => []);
    const fieldSharedIndex: Map<string, number>[] = Array.from({ length: fieldCount }, () => new Map());
    const rawRecords: SharedItemValue[][] = [];

    for (let r = 0; r < recordCount; r++) {
      const rowValues: SharedItemValue[] = [];
      for (let c = 0; c < fieldCount; c++) {
        const val = resolved.consolidationRows
          ? resolved.consolidationRows[r]![c]!
          : readCellSharedValue(resolved.sheet, resolved.dataArea.row + r, resolved.dataArea.column + c);
        rowValues.push(val);
        const key = sharedItemKey(val);
        const map = fieldSharedIndex[c]!;
        if (!map.has(key)) {
          map.set(key, fieldSharedItems[c]!.length);
          fieldSharedItems[c]!.push(val);
        }
      }
      rawRecords.push(rowValues);
    }

    // Ensure explicitly hidden items exist in sharedItems so index references stay valid.
    for (let c = 0; c < fieldCount; c++) {
      const fieldName = resolved.headers[c]!;
      const hiddenSet = hiddenItemsByField.get(fieldName);
      if (!hiddenSet) continue;
      const map = fieldSharedIndex[c]!;
      for (const item of hiddenSet) {
        if (!map.has(item)) {
          map.set(item, fieldSharedItems[c]!.length);
          fieldSharedItems[c]!.push(item === '(blank)' ? { kind: 'blank' } : { kind: 'string', value: item });
        }
      }
    }

    const serialToIso = (serial: number): string => {
      const dt = new Date(Math.round((serial - 25_569) * 86_400_000));
      return dt.toISOString().slice(0, 19);
    };
    const formatDotDate = (serial: number): string => {
      const iso = serialToIso(serial).slice(0, 10);
      const [y, m, d] = iso.split('-');
      return `${d}.${m}.${y}`;
    };
    const connectedSlicers = (document.slicers ?? []).filter(s => s.pivotIds.includes(pivot.id));
    const connectedSlicerFields = new Set(connectedSlicers.map(s => s.fieldName));
    const connectedTimelines = (document.timelines ?? []).filter(tl => tl.pivotIds.includes(pivot.id));
    const connectedTimelineFields = new Set(connectedTimelines.map(tl => tl.fieldName));
    const dateGroupBySet = new Set(['years', 'quarters', 'months', 'days', 'hours', 'minutes', 'seconds']);
    const dateGroupBaseFields = new Set(
      (pivot.fieldGroups ?? []).filter(fg => dateGroupBySet.has(fg.groupBy)).map(fg => fg.baseField),
    );
    const allGroupBaseFields = new Set((pivot.fieldGroups ?? []).map(fg => fg.baseField));
    const groupByLabel = (gb: string) =>
      gb === 'years' ? 'Years' : gb === 'quarters' ? 'Quarters' : gb === 'months' ? 'Months' :
      gb === 'days' ? 'Days' : gb === 'hours' ? 'Hours' : gb === 'minutes' ? 'Minutes' :
      gb === 'seconds' ? 'Seconds' : 'Groups';
    const rawVirtualGroups = (pivot.fieldGroups ?? []).filter(fg => fg.name !== fg.baseField);
    const promotedAxisFieldByName = new Map<string, { readonly virtualIdx: number; readonly group: NonNullable<PivotTableDocument['fieldGroups']>[number] }>();
    const promotedBaseFields = new Set<string>();
    const virtualGroups: NonNullable<PivotTableDocument['fieldGroups']>[number][] = [...rawVirtualGroups];
    const usedFieldNames = new Set(resolved.headers.map(h => h.toLowerCase()));
    for (const fg of rawVirtualGroups) usedFieldNames.add(fg.name.toLowerCase());
    for (const fg of pivot.fieldGroups ?? []) {
      if (fg.name !== fg.baseField) continue;
      if (!connectedSlicerFields.has(fg.baseField) && !connectedTimelineFields.has(fg.baseField)) continue;
      let vName = `${groupByLabel(fg.groupBy)} (${fg.baseField})`;
      let suffix = 1;
      while (usedFieldNames.has(vName.toLowerCase())) {
        vName = `${groupByLabel(fg.groupBy)} (${fg.baseField}) ${suffix++}`;
      }
      usedFieldNames.add(vName.toLowerCase());
      const promoted = { ...fg, name: vName };
      const virtualIdx = fieldCount + virtualGroups.length;
      virtualGroups.push(promoted);
      promotedAxisFieldByName.set(fg.baseField, { virtualIdx, group: promoted });
      promotedBaseFields.add(fg.baseField);
    }
    const virtualGroupByBase = new Map<string, number>();
    for (let gi = 0; gi < virtualGroups.length; gi++) {
      fieldIndexByName.set(virtualGroups[gi]!.name, fieldCount + gi);
      if (!virtualGroupByBase.has(virtualGroups[gi]!.baseField)) {
        virtualGroupByBase.set(virtualGroups[gi]!.baseField, fieldCount + gi);
      }
    }

    const buildGroupItems = (
      fg: NonNullable<PivotTableDocument['fieldGroups']>[number],
      baseItems: readonly SharedItemValue[],
    ): string[] => {
      const nums = baseItems.filter((it): it is { kind: 'number'; value: number } => it.kind === 'number').map(it => it.value);
      const minNum = nums.length > 0 ? Math.min(...nums) : 0;
      const maxNum = nums.length > 0 ? Math.max(...nums) : 0;
      if (fg.groupBy === 'months') {
        const s = fg.start !== undefined ? formatDotDate(fg.start) : formatDotDate(minNum);
        const e = fg.end !== undefined ? formatDotDate(fg.end) : formatDotDate(maxNum);
        return [`<${s}`, 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', `>${e}`];
      }
      if (fg.groupBy === 'quarters') {
        const s = fg.start !== undefined ? formatDotDate(fg.start) : formatDotDate(minNum);
        const e = fg.end !== undefined ? formatDotDate(fg.end) : formatDotDate(maxNum);
        return [`<${s}`, 'Qtr1', 'Qtr2', 'Qtr3', 'Qtr4', `>${e}`];
      }
      if (fg.groupBy === 'years') {
        const startY = Number(serialToIso(fg.start ?? minNum).slice(0, 4));
        const endY = Number(serialToIso(fg.end ?? maxNum).slice(0, 4));
        const items: string[] = [`<${startY}`];
        for (let y = startY; y <= endY; y++) items.push(String(y));
        items.push(`>${endY}`);
        return items;
      }
      if (fg.groupBy === 'range') {
        const start = fg.start ?? minNum;
        const end = fg.end ?? maxNum;
        const step = Math.max(1e-9, fg.step ?? 10);
        const items: string[] = [`<${start}`];
        for (let cur = start; cur <= end; cur += step) {
          items.push(`${cur}-${cur + step - 1}`);
        }
        items.push(`>${end}`);
        return items;
      }
      return ['<(start)', 'Item', '>(end)'];
    };

    const groupItemIndexForValue = (
      fg: NonNullable<PivotTableDocument['fieldGroups']>[number],
      val: SharedItemValue,
      baseItems: readonly SharedItemValue[],
    ): number => {
      const gItems = buildGroupItems(fg, baseItems);
      if (val.kind !== 'number') return 0;
      if (fg.groupBy === 'months') {
        if (fg.start !== undefined && val.value < fg.start) return 0;
        if (fg.end !== undefined && val.value > fg.end) return gItems.length - 1;
        const m = new Date(Math.round((val.value - 25_569) * 86_400_000)).getUTCMonth();
        return Math.min(12, Math.max(1, m + 1));
      }
      if (fg.groupBy === 'quarters') {
        if (fg.start !== undefined && val.value < fg.start) return 0;
        if (fg.end !== undefined && val.value > fg.end) return gItems.length - 1;
        const m = new Date(Math.round((val.value - 25_569) * 86_400_000)).getUTCMonth();
        return Math.floor(m / 3) + 1;
      }
      if (fg.groupBy === 'years') {
        const nums = baseItems.filter((it): it is { kind: 'number'; value: number } => it.kind === 'number').map(it => it.value);
        const startY = Number(serialToIso(fg.start ?? (nums.length ? Math.min(...nums) : 0)).slice(0, 4));
        const endY = Number(serialToIso(fg.end ?? (nums.length ? Math.max(...nums) : 0)).slice(0, 4));
        const y = Number(serialToIso(val.value).slice(0, 4));
        if (y < startY) return 0;
        if (y > endY) return gItems.length - 1;
        return y - startY + 1;
      }
      if (fg.groupBy === 'range') {
        const nums = baseItems.filter((it): it is { kind: 'number'; value: number } => it.kind === 'number').map(it => it.value);
        const start = fg.start ?? (nums.length ? Math.min(...nums) : 0);
        const end = fg.end ?? (nums.length ? Math.max(...nums) : 0);
        const step = Math.max(1e-9, fg.step ?? 10);
        if (val.value < start) return 0;
        if (val.value > end) return gItems.length - 1;
        return Math.min(gItems.length - 2, Math.floor((val.value - start) / step) + 1);
      }
      return 1;
    };

    const serializeGroupItemsXml = (items: readonly string[]): string =>
      `<groupItems count="${items.length}">${items.map(s => `<s v="${escapeAttribute(s)}"/>`).join('')}</groupItems>`;

    // connectedSlicers, connectedSlicerFields, connectedTimelines, connectedTimelineFields computed above.

    const columnNumberFormats: (string | undefined)[] = resolved.headers.map((_, c) => {
      if (resolved.consolidationRows) return undefined;
      for (let r = 0; r < recordCount; r++) {
        const cell = findCell(resolved.sheet, { row: resolved.dataArea.row + r, column: resolved.dataArea.column + c });
        if (cell?.style?.numberFormat && cell.style.numberFormat !== 'General') {
          return cell.style.numberFormat;
        }
      }
      return undefined;
    });

    const cacheFieldsXml = resolved.headers.map((name, idx) => {
      const items = fieldSharedItems[idx]!;
      const colNumFmt = columnNumberFormats[idx];
      const numFmtId = colNumFmt ? numberFormatIdOf(colNumFmt) : 0;
      const isConnectedFilterField = connectedSlicerFields.has(name) || connectedTimelineFields.has(name);
      const isAxisOrFilter = rowAxisSet.has(name) || colAxisSet.has(name) || filterSet.has(name) || allGroupBaseFields.has(name) || isConnectedFilterField;
      const shouldEmitShared = isAxisOrFilter && items.length > 0;

      let hasBlank = false;
      let hasString = false;
      let hasNumber = false;
      let hasBool = false;
      let allIntegers = true;
      let minValue: number | undefined;
      let maxValue: number | undefined;
      for (const item of items) {
        if (item.kind === 'blank') {
          hasBlank = true;
        } else if (item.kind === 'string') {
          hasString = true;
        } else if (item.kind === 'boolean') {
          hasBool = true;
        } else if (item.kind === 'number') {
          hasNumber = true;
          if (!Number.isInteger(item.value)) allIntegers = false;
          if (minValue === undefined || item.value < minValue) minValue = item.value;
          if (maxValue === undefined || item.value > maxValue) maxValue = item.value;
        }
      }
      const isDateField = (dateGroupBaseFields.has(name) || connectedTimelineFields.has(name) || (colNumFmt !== undefined && isDateNumberFormat(colNumFmt))) && hasNumber && !hasString && !hasBool;
      const typeKinds = (hasString ? 1 : 0) + (hasNumber ? 1 : 0) + (hasBool ? 1 : 0);
      const containsMixedTypes = typeKinds > 1;
      const containsSemiMixedTypes = hasBlank || hasString || typeKinds > 1;
      const sharedAttrs: string[] = [];
      if (isDateField) {
        if (!hasBlank) sharedAttrs.push('containsSemiMixedTypes="0"');
        sharedAttrs.push('containsNonDate="0"', 'containsDate="1"', 'containsString="0"');
        if (hasBlank) sharedAttrs.push('containsBlank="1"');
        if (minValue !== undefined && maxValue !== undefined) {
          sharedAttrs.push(`minDate="${serialToIso(minValue)}"`, `maxDate="${serialToIso(maxValue)}"`);
        }
      } else {
        if (!containsSemiMixedTypes && items.length > 0) sharedAttrs.push('containsSemiMixedTypes="0"');
        if (hasBlank) sharedAttrs.push('containsBlank="1"');
        if (!hasString && items.length > 0) sharedAttrs.push('containsString="0"');
        if (containsMixedTypes) sharedAttrs.push('containsMixedTypes="1"');
        if (hasNumber) sharedAttrs.push('containsNumber="1"');
        if (hasNumber && allIntegers) sharedAttrs.push('containsInteger="1"');
        if (hasNumber && minValue !== undefined && maxValue !== undefined) {
          sharedAttrs.push(`minValue="${minValue}"`, `maxValue="${maxValue}"`);
        }
      }
      if (shouldEmitShared) sharedAttrs.push(`count="${items.length}"`);
      const attrStr = sharedAttrs.length > 0 ? ' ' + sharedAttrs.join(' ') : '';
      const sharedItemEls = items.map(it =>
        isDateField && it.kind === 'number' ? `<d v="${serialToIso(it.value)}"/>` : serializeSharedItem(it),
      ).join('');
      const sharedItemsXml = shouldEmitShared
        ? `<sharedItems${attrStr}>${sharedItemEls}</sharedItems>`
        : `<sharedItems${attrStr}/>`;
      const inPlaceGroup = promotedBaseFields.has(name)
        ? undefined
        : (pivot.fieldGroups ?? []).find(fg => fg.name === name && fg.baseField === name);
      if (inPlaceGroup) {
        const rangeAttrs: string[] = [`groupBy="${inPlaceGroup.groupBy}"`];
        if (inPlaceGroup.groupBy === 'range') {
          if (inPlaceGroup.start !== undefined) rangeAttrs.push(`startNum="${inPlaceGroup.start}"`);
          if (inPlaceGroup.end !== undefined) rangeAttrs.push(`endNum="${inPlaceGroup.end}"`);
          if (inPlaceGroup.step !== undefined) rangeAttrs.push(`groupInterval="${inPlaceGroup.step}"`);
        } else {
          const startSerial = inPlaceGroup.start ?? minValue;
          const endSerial = inPlaceGroup.end ?? maxValue;
          if (startSerial !== undefined) rangeAttrs.push(`startDate="${serialToIso(startSerial)}"`);
          if (endSerial !== undefined) rangeAttrs.push(`endDate="${serialToIso(endSerial)}"`);
        }
        const gItems = buildGroupItems(inPlaceGroup, items);
        return `<cacheField name="${escapeAttribute(name)}" numFmtId="${numFmtId}">${sharedItemsXml}<fieldGroup><rangePr ${rangeAttrs.join(' ')}/>${serializeGroupItemsXml(gItems)}</fieldGroup></cacheField>`;
      }
      const parIdx = virtualGroupByBase.get(name);
      const parXml = parIdx !== undefined ? `<fieldGroup par="${parIdx}"/>` : '';
      return `<cacheField name="${escapeAttribute(name)}" numFmtId="${numFmtId}">${sharedItemsXml}${parXml}</cacheField>`;
    }).join('');

    const locArea: CellExtent = pivot.extent ?? {
      row: pivot.target.row,
      column: pivot.target.column,
      rows: 1,
      columns: 1,
    };
    const targetSheet = document.sheets[targetSheetIndex]!;
    const pivotEndRow = locArea.row + Math.max(1, locArea.rows) - 1;
    const hasCustomPivotRowHeights = targetSheet.rows.some(
      r => r.size !== undefined && r.index >= locArea.row && r.index <= pivotEndRow,
    );
    const refreshOnLoadAttr = pivot.refreshOnOpen !== undefined
      ? (pivot.refreshOnOpen ? ' refreshOnLoad="1"' : '')
      : (!hasCustomPivotRowHeights || (pivot.fieldGroups?.length ?? 0) > 0 || connectedTimelines.length > 0 || connectedSlicers.length > 0 ? ' refreshOnLoad="1"' : '');

    const virtualGroupCacheFieldsXml = virtualGroups.map(fg => {
      const baseIdx = fieldIndexByName.get(fg.baseField) ?? 0;
      const baseItems = fieldSharedItems[baseIdx] ?? [];
      const rangeAttrs: string[] = [`groupBy="${fg.groupBy}"`];
      if (fg.groupBy === 'range') {
        if (fg.start !== undefined) rangeAttrs.push(`startNum="${fg.start}"`);
        if (fg.end !== undefined) rangeAttrs.push(`endNum="${fg.end}"`);
        if (fg.step !== undefined) rangeAttrs.push(`groupInterval="${fg.step}"`);
      } else {
        if (fg.start !== undefined) rangeAttrs.push(`startDate="${serialToIso(fg.start)}"`);
        if (fg.end !== undefined) rangeAttrs.push(`endDate="${serialToIso(fg.end)}"`);
      }
      const gItems = buildGroupItems(fg, baseItems);
      return `<cacheField name="${escapeAttribute(fg.name)}" numFmtId="0" databaseField="0"><fieldGroup base="${baseIdx}"><rangePr ${rangeAttrs.join(' ')}/>${serializeGroupItemsXml(gItems)}</fieldGroup></cacheField>`;
    }).join('');
    const virtualGroupPivotFieldsXml = virtualGroups.map(fg => {
      const matchesAxis = (fieldName: string) =>
        fieldName === fg.name || promotedAxisFieldByName.get(fieldName)?.group.name === fg.name;
      const inRow = pivot.rows.some(r => matchesAxis(r.fieldName));
      const inCol = pivot.columns.some(c => matchesAxis(c.fieldName));
      const inFilter = pivot.filters.some(f => matchesAxis(f.fieldName));
      const axisAttr = inRow ? ' axis="axisRow"' : inCol ? ' axis="axisCol"' : inFilter ? ' axis="axisPage"' : '';
      if (inRow || inCol || inFilter) {
        const baseIdx = fieldIndexByName.get(fg.baseField) ?? 0;
        const gItems = buildGroupItems(fg, fieldSharedItems[baseIdx] ?? []);
        const hiddenSet = hiddenItemsByField.get(fg.name) ?? hiddenItemsByField.get(fg.baseField);
        const itemEls = gItems.map((label, i) => {
          const hidden = hiddenSet?.has(label) ? ' h="1"' : '';
          return `<item x="${i}"${hidden}/>`;
        });
        itemEls.push('<item t="default"/>');
        return `<pivotField${axisAttr} showAll="0"><items count="${itemEls.length}">${itemEls.join('')}</items></pivotField>`;
      }
      return `<pivotField${axisAttr} showAll="0"/>`;
    }).join('');

    const calcFields = (pivot.calculatedFields ?? []).filter(cf => cf.name.trim() && cf.formula.trim());
    const allCacheFieldCount = fieldCount + virtualGroups.length + calcFields.length;
    for (let ci = 0; ci < calcFields.length; ci++) {
      fieldIndexByName.set(calcFields[ci]!.name, fieldCount + virtualGroups.length + ci);
    }
    const calcCacheFieldsXml = calcFields.map(cf =>
      `<cacheField name="${escapeAttribute(cf.name)}" numFmtId="0" formula="${escapeAttribute(cf.formula.replace(/^=/u, ''))}" databaseField="0"/>`,
    ).join('');
    const calcPivotFieldsXml = calcFields.map(() => '<pivotField dataField="1" showAll="0"/>').join('');

    const timelineCacheExt = connectedTimelines.length > 0
      ? `<ext uri="{5DA0FC9A-693D-419c-AD59-312A39285967}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:timelinePivotCacheDefinition/></ext>`
      : '';
    const cacheDefXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<pivotCacheDefinition xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}" r:id="rId1"${refreshOnLoadAttr} createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${recordCount}">` +
      `${resolved.cacheSourceXml}` +
      `<cacheFields count="${allCacheFieldCount}">${cacheFieldsXml}${virtualGroupCacheFieldsXml}${calcCacheFieldsXml}</cacheFields>` +
      `<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotCacheDefinition pivotCacheId="${cacheId}"/></ext>${timelineCacheExt}</extLst>` +
      '</pivotCacheDefinition>';

    const cacheDefRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<Relationships xmlns="${packageRelationshipNamespace}">` +
      `<Relationship Id="rId1" Type="${pivotCacheRecordsRelType}" Target="pivotCacheRecords${pivotNumber}.xml"/>` +
      '</Relationships>';

    const recordsXml = rawRecords.map(row => {
      const cellsXml = row.map((val, c) => {
        const name = resolved.headers[c]!;
        const isAxisOrFilter = rowAxisSet.has(name) || colAxisSet.has(name) || filterSet.has(name) || allGroupBaseFields.has(name) || connectedSlicerFields.has(name) || connectedTimelineFields.has(name);
        if (isAxisOrFilter && fieldSharedItems[c]!.length > 0) {
          const itemIdx = fieldSharedIndex[c]!.get(sharedItemKey(val)) ?? 0;
          return `<x v="${itemIdx}"/>`;
        }
        return serializeSharedItem(val);
      }).join('');
      return `<r>${cellsXml}</r>`;
    }).join('');

    const cacheRecordsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<pivotCacheRecords xmlns="${spreadsheetNamespace}" count="${recordCount}">${recordsXml}</pivotCacheRecords>`;

    const filterCount = pivot.filters.length;
    const wrapRaw = Math.max(0, Math.floor(pivot.filterFieldsPerColumn ?? 0));
    const overThenDown = pivot.filterLayout === 'overThenDown';
    const wrap = wrapRaw > 0 ? wrapRaw : filterCount;
    const rowPageCount = filterCount > 0
      ? (overThenDown ? Math.ceil(filterCount / wrap) : Math.min(filterCount, wrap))
      : 0;
    const colPageCount = filterCount > 0
      ? (overThenDown ? Math.min(filterCount, wrap) : Math.ceil(filterCount / wrap))
      : 0;
    const bodyRowOffset = rowPageCount > 0 ? rowPageCount + 1 : 0;
    const exportLocArea = bodyRowOffset > 0
      ? {
          row: locArea.row + bodyRowOffset,
          column: locArea.column,
          rows: Math.max(1, locArea.rows - bodyRowOffset),
          columns: locArea.columns,
        }
      : locArea;
    const locRef = formatRef(exportLocArea);
    const pageCountAttrs = rowPageCount > 0
      ? ` rowPageCount="${rowPageCount}" colPageCount="${colPageCount}"`
      : '';
    const firstHeaderRow = 1;
    const firstDataRow = Math.max(
      1,
      (pivot.columns.length > 0 ? pivot.columns.length + 1 : 0) +
      (pivot.values.length > 1 && !pivot.valuesInRows ? 1 : 0),
    );
    const firstDataCol = pivot.rows.length > 0 ? 1 : 0;

    const sortedItemIndicesByField = new Map<string, number[]>();
    const compareSharedItems = (a: SharedItemValue, b: SharedItemValue, dir: 'asc' | 'desc'): number => {
      const ka = sharedItemKey(a);
      const kb = sharedItemKey(b);
      const cmp = ka.localeCompare(kb, undefined, { numeric: true, sensitivity: 'base' });
      return dir === 'desc' ? -cmp : cmp;
    };

    const pivotFieldsXml = resolved.headers.map((name, idx) => {
      const isPromotedBase = promotedBaseFields.has(name);
      const rowField = isPromotedBase ? undefined : pivot.rows.find(r => r.fieldName === name);
      const colField = isPromotedBase ? undefined : pivot.columns.find(c => c.fieldName === name);
      const axisField = rowField ?? colField;
      const isPage = !isPromotedBase && filterSet.has(name);
      const isData = dataFieldSet.has(name);
      const attrs: string[] = [];
      if (rowField) attrs.push('axis="axisRow"');
      else if (colField) attrs.push('axis="axisCol"');
      else if (isPage) attrs.push('axis="axisPage"');
      if (isData) attrs.push('dataField="1"');
      attrs.push('showAll="0"');
      if (axisField) {
        const sortDir: 'asc' | 'desc' = axisField.sort?.direction === 'desc' ? 'desc' : 'asc';
        attrs.push(`sortType="${sortDir === 'desc' ? 'descending' : 'ascending'}"`);
      }
      if (axisField?.subtotal === 'none') attrs.push('defaultSubtotal="0"');
      if (rowField && pivot.subtotals === 'bottom') attrs.push('subtotalTop="0"');
      if (axisField?.numberFormat) {
        const nfId = numberFormatIdOf(axisField.numberFormat);
        if (nfId > 0) attrs.push(`numFmtId="${nfId}"`);
      }

      let autoSortScopeXml = '';
      if (axisField?.sort?.byValueFieldId) {
        const vIdx = pivot.values.findIndex(v => v.id === axisField.sort!.byValueFieldId);
        if (vIdx >= 0) {
          const refs: string[] = [
            `<reference field="4294967294" count="1" selected="0"><x v="${vIdx}"/></reference>`,
          ];
          for (const scopeEntry of axisField.sort.byScope ?? []) {
            const sFieldIdx = fieldIndexByName.get(scopeEntry.fieldName);
            if (sFieldIdx === undefined) continue;
            const sItemIdx = fieldSharedItems[sFieldIdx]!.findIndex(
              si => sharedItemKey(si).toLowerCase() === scopeEntry.itemLabel.toLowerCase(),
            );
            if (sItemIdx >= 0) {
              refs.push(`<reference field="${sFieldIdx}" count="1" selected="0"><x v="${sItemIdx}"/></reference>`);
            }
          }
          autoSortScopeXml =
            `<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0">` +
            `<references count="${refs.length}">${refs.join('')}</references>` +
            `</pivotArea></autoSortScope>`;
        }
      }

      const isConnectedFilter = connectedSlicerFields.has(name) || connectedTimelineFields.has(name);
      if (rowField || colField || isPage || isConnectedFilter) {
        const items = fieldSharedItems[idx]!;
        const hiddenSet = hiddenItemsByField.get(name);
        const activeSlicer = connectedSlicers.find(s => s.fieldName === name && s.selectedItems !== undefined);
        const slicerSelectedLower = activeSlicer ? new Set(activeSlicer.selectedItems!.map(s => s.toLowerCase())) : undefined;
        const inPlaceGroup = promotedBaseFields.has(name)
          ? undefined
          : (pivot.fieldGroups ?? []).find(fg => fg.name === name && fg.baseField === name);
        if (inPlaceGroup) {
          const gItems = buildGroupItems(inPlaceGroup, items);
          const itemEls = gItems.map((label, itemIdx) => {
            const hidden = (hiddenSet?.has(label) || (slicerSelectedLower !== undefined && !slicerSelectedLower.has(label.toLowerCase()))) ? ' h="1"' : '';
            return `<item x="${itemIdx}"${hidden}/>`;
          });
          itemEls.push('<item t="default"/>');
          return `<pivotField ${attrs.join(' ')}><items count="${itemEls.length}">${itemEls.join('')}</items>${autoSortScopeXml}</pivotField>`;
        }
        const sortDir: 'asc' | 'desc' = axisField?.sort?.direction === 'desc' ? 'desc' : 'asc';
        const orderedIndices = items
          .map((_, itemIdx) => itemIdx)
          .sort((ia, ib) => compareSharedItems(items[ia]!, items[ib]!, sortDir));
        sortedItemIndicesByField.set(name, orderedIndices);
        const itemEls = orderedIndices.map(itemIdx => {
          const item = items[itemIdx]!;
          const key = sharedItemKey(item);
          const hidden = (hiddenSet?.has(key) || (!isPromotedBase && slicerSelectedLower !== undefined && !slicerSelectedLower.has(key.toLowerCase()))) ? ' h="1"' : '';
          return `<item x="${itemIdx}"${hidden}/>`;
        });
        itemEls.push('<item t="default"/>');
        return `<pivotField ${attrs.join(' ')}><items count="${itemEls.length}">${itemEls.join('')}</items>${autoSortScopeXml}</pivotField>`;
      }
      return autoSortScopeXml
        ? `<pivotField ${attrs.join(' ')}>${autoSortScopeXml}</pivotField>`
        : `<pivotField ${attrs.join(' ')}/>`;
    }).join('');

    const buildAxisItemsXml = (
      tag: 'rowItems' | 'colItems',
      axisFields: readonly { readonly fieldName: string; readonly subtotal?: string }[],
      includeGrand: boolean,
      subtotalsMode: PivotTableDocument['subtotals'],
      trailingValueCount: number,
      valuesPosition?: number,
    ): string => {
      const itemsOut: string[] = [];
      const emitX = (itemIdx: number) => (itemIdx === 0 ? '<x/>' : `<x v="${itemIdx}"/>`);

      if (axisFields.length === 0) {
        if (trailingValueCount > 1) {
          for (let vi = 0; vi < trailingValueCount; vi++) {
            itemsOut.push(`<i i="${vi}">${vi === 0 ? '<x/>' : `<x v="${vi}"/>`}</i>`);
          }
        } else if (includeGrand) {
          itemsOut.push('<i t="grand"><x/></i>');
        } else {
          itemsOut.push('<i/>');
        }
        return `<${tag} count="${itemsOut.length}">${itemsOut.join('')}</${tag}>`;
      }

      const fieldIndices = axisFields
        .map(f => {
          const promoted = promotedAxisFieldByName.get(f.fieldName);
          return {
            fieldName: promoted ? promoted.group.name : f.fieldName,
            idx: promoted ? promoted.virtualIdx : fieldIndexByName.get(f.fieldName),
            subtotal: f.subtotal,
            fieldGroup: promoted ? promoted.group : (pivot.fieldGroups ?? []).find(fg => fg.name === f.fieldName),
          };
        })
        .filter((e): e is {
          fieldName: string;
          idx: number;
          subtotal: string | undefined;
          fieldGroup: NonNullable<PivotTableDocument['fieldGroups']>[number] | undefined;
        } => e.idx !== undefined && (e.idx < fieldCount || e.fieldGroup !== undefined));

      if (fieldIndices.length === 0) {
        itemsOut.push(includeGrand ? '<i t="grand"><x/></i>' : '<i/>');
        return `<${tag} count="${itemsOut.length}">${itemsOut.join('')}</${tag}>`;
      }

      const visibleTuples: number[][] = [];
      const seenTupleKeys = new Set<string>();
      for (const rec of rawRecords) {
        const slicerExcluded = connectedSlicers.some(slicer => {
          if (!slicer.selectedItems?.length) return false;
          const sIdx = fieldIndexByName.get(slicer.fieldName);
          if (sIdx === undefined) return false;
          const val = rec[sIdx]!;
          const rawKey = sharedItemKey(val).toLowerCase();
          const inPlace = (pivot.fieldGroups ?? []).find(fg => fg.name === slicer.fieldName && fg.baseField === slicer.fieldName);
          const groupLabel = inPlace
            ? (buildGroupItems(inPlace, fieldSharedItems[sIdx] ?? [])[groupItemIndexForValue(inPlace, val, fieldSharedItems[sIdx] ?? [])] ?? '').toLowerCase()
            : undefined;
          return !slicer.selectedItems.some(sel => {
            const lower = sel.toLowerCase();
            return lower === rawKey || (groupLabel !== undefined && lower === groupLabel);
          });
        });
        if (slicerExcluded) continue;
        const timelineExcluded = connectedTimelines.some(tl => {
          if (!tl.startDate && !tl.endDate) return false;
          const tIdx = fieldIndexByName.get(tl.fieldName);
          if (tIdx === undefined) return false;
          const val = rec[tIdx]!;
          const scalar = val.kind === 'number' ? val.value : val.kind === 'string' ? val.value : null;
          const iso = parsePivotDateValue(scalar, columnNumberFormats[tIdx]);
          if (!iso) return true;
          return !dateMatchesTimelineRange(iso, tl.startDate, tl.endDate);
        });
        if (timelineExcluded) continue;
        const tuple: number[] = [];
        let hidden = false;
        for (const f of fieldIndices) {
          if (f.fieldGroup) {
            const baseIdx = fieldIndexByName.get(f.fieldGroup.baseField) ?? 0;
            const baseItems = fieldSharedItems[baseIdx] ?? [];
            const gItems = buildGroupItems(f.fieldGroup, baseItems);
            const itemIdx = groupItemIndexForValue(f.fieldGroup, rec[baseIdx]!, baseItems);
            const label = gItems[itemIdx] ?? '';
            if (hiddenItemsByField.get(f.fieldName)?.has(label)) {
              hidden = true;
              break;
            }
            tuple.push(itemIdx);
          } else {
            const val = rec[f.idx]!;
            const key = sharedItemKey(val);
            if (hiddenItemsByField.get(f.fieldName)?.has(key)) {
              hidden = true;
              break;
            }
            tuple.push(fieldSharedIndex[f.idx]!.get(key) ?? 0);
          }
        }
        if (hidden) continue;
        const tKey = tuple.join('\u0000');
        if (!seenTupleKeys.has(tKey)) {
          seenTupleKeys.add(tKey);
          visibleTuples.push(tuple);
        }
      }

      const rankMaps = fieldIndices.map(f => {
        if (f.fieldGroup) return new Map<number, number>();
        const order = sortedItemIndicesByField.get(f.fieldName) ?? [];
        const map = new Map<number, number>();
        order.forEach((origIdx, pos) => map.set(origIdx, pos));
        return map;
      });
      visibleTuples.sort((a, b) => {
        for (let k = 0; k < fieldIndices.length; k++) {
          const ra = rankMaps[k]!.get(a[k]!) ?? a[k]!;
          const rb = rankMaps[k]!.get(b[k]!) ?? b[k]!;
          if (ra !== rb) return ra - rb;
        }
        return 0;
      });

      const showTopSubtotals = tag === 'rowItems' && fieldIndices.length > 1 && subtotalsMode !== 'off' && subtotalsMode !== 'bottom';
      const showBottomSubtotals = (tag === 'rowItems' && fieldIndices.length > 1 && subtotalsMode === 'bottom') ||
        (tag === 'colItems' && fieldIndices.length > 1 && subtotalsMode !== 'off');

      const emitGroup = (depth: number, tuples: readonly number[][], prevPrefix: number[]) => {
        if (tuples.length === 0) return;
        const isLeaf = depth === fieldIndices.length - 1;
        let gStart = 0;
        while (gStart < tuples.length) {
          const valIdx = tuples[gStart]![depth]!;
          let gEnd = gStart + 1;
          while (gEnd < tuples.length && tuples[gEnd]![depth] === valIdx) gEnd++;
          const group = tuples.slice(gStart, gEnd);

          let sharedPrefixLen = 0;
          if (prevPrefix.length > 0) {
            while (sharedPrefixLen < depth && prevPrefix[sharedPrefixLen] === tuples[gStart]![sharedPrefixLen]) {
              sharedPrefixLen++;
            }
          }

          if (isLeaf) {
            if (trailingValueCount > 1) {
              const insertAt = Math.max(0, Math.min(fieldIndices.length, valuesPosition ?? fieldIndices.length));
              for (let vi = 0; vi < trailingValueCount; vi++) {
                const full = [...tuples[gStart]!];
                full.splice(insertAt, 0, vi);
                let leafShared = 0;
                if (prevPrefix.length > 0) {
                  while (leafShared < full.length - 1 && prevPrefix[leafShared] === full[leafShared]) {
                    leafShared++;
                  }
                }
                const rAttr = leafShared > 0 ? ` r="${leafShared}"` : '';
                const iAttr = vi > 0 ? ` i="${vi}"` : '';
                const xs = full.slice(leafShared).map(emitX).join('');
                itemsOut.push(`<i${rAttr}${iAttr}>${xs}</i>`);
                prevPrefix.splice(0, prevPrefix.length, ...full);
              }
            } else {
              const rAttr = sharedPrefixLen > 0 ? ` r="${sharedPrefixLen}"` : '';
              const xs = tuples[gStart]!.slice(sharedPrefixLen).map(emitX).join('');
              itemsOut.push(`<i${rAttr}>${xs}</i>`);
              prevPrefix.splice(0, prevPrefix.length, ...tuples[gStart]!);
            }
          } else {
            const fieldAllowsSubtotal = fieldIndices[depth]!.subtotal !== 'none';
            if (showTopSubtotals && fieldAllowsSubtotal) {
              const rAttr = sharedPrefixLen > 0 ? ` r="${sharedPrefixLen}"` : '';
              const prefixSlice = tuples[gStart]!.slice(sharedPrefixLen, depth + 1);
              itemsOut.push(`<i${rAttr}>${prefixSlice.map(emitX).join('')}</i>`);
              prevPrefix.splice(0, prevPrefix.length, ...tuples[gStart]!.slice(0, depth + 1));
            }
            emitGroup(depth + 1, group, prevPrefix);
            if (showBottomSubtotals && fieldAllowsSubtotal) {
              const subPrefixSlice = tuples[gStart]!.slice(0, depth + 1);
              itemsOut.push(`<i t="default">${subPrefixSlice.map(emitX).join('')}</i>`);
              prevPrefix.splice(0, prevPrefix.length, ...subPrefixSlice);
            }
          }
          gStart = gEnd;
        }
      };

      const prevPrefix: number[] = [];
      emitGroup(0, visibleTuples, prevPrefix);

      if (includeGrand) {
        if (trailingValueCount > 1) {
          for (let vi = 0; vi < trailingValueCount; vi++) {
            const iAttr = vi > 0 ? ` i="${vi}"` : '';
            itemsOut.push(`<i t="grand"${iAttr}><x/></i>`);
          }
        } else {
          itemsOut.push('<i t="grand"><x/></i>');
        }
      }
      if (itemsOut.length === 0) itemsOut.push('<i/>');
      return `<${tag} count="${itemsOut.length}">${itemsOut.join('')}</${tag}>`;
    };

    const rowFieldEntries: string[] = [];
    for (const r of pivot.rows) {
      const idx = promotedAxisFieldByName.get(r.fieldName)?.virtualIdx ?? fieldIndexByName.get(r.fieldName);
      if (idx !== undefined) rowFieldEntries.push(`<field x="${idx}"/>`);
    }
    if (pivot.valuesInRows && pivot.values.length > 1) {
      const insertAt = Math.max(0, Math.min(rowFieldEntries.length, pivot.valuesPosition ?? rowFieldEntries.length));
      rowFieldEntries.splice(insertAt, 0, '<field x="-2"/>');
    }
    const rowFieldsXml = rowFieldEntries.length > 0
      ? `<rowFields count="${rowFieldEntries.length}">${rowFieldEntries.join('')}</rowFields>`
      : '';

    const colFieldEntries: string[] = [];
    for (const c of pivot.columns) {
      const idx = promotedAxisFieldByName.get(c.fieldName)?.virtualIdx ?? fieldIndexByName.get(c.fieldName);
      if (idx !== undefined) colFieldEntries.push(`<field x="${idx}"/>`);
    }
    if (!pivot.valuesInRows && pivot.values.length > 1) {
      const insertAt = Math.max(0, Math.min(colFieldEntries.length, pivot.valuesPosition ?? colFieldEntries.length));
      colFieldEntries.splice(insertAt, 0, '<field x="-2"/>');
    }
    const colFieldsXml = colFieldEntries.length > 0
      ? `<colFields count="${colFieldEntries.length}">${colFieldEntries.join('')}</colFields>`
      : '';

    const pageFieldEntries: string[] = [];
    for (const f of pivot.filters) {
      const idx = fieldIndexByName.get(f.fieldName);
      if (idx === undefined) continue;
      const items = fieldSharedItems[idx]!;
      const hiddenSet = f.hiddenItems ? new Set(f.hiddenItems) : undefined;
      const visibleIndices = hiddenSet
        ? items.map((item, itemIdx) => (hiddenSet.has(sharedItemKey(item)) ? -1 : itemIdx)).filter(i => i >= 0)
        : [];
      const itemAttr = hiddenSet && visibleIndices.length === 1 ? ` item="${visibleIndices[0]}"` : '';
      pageFieldEntries.push(`<pageField fld="${idx}"${itemAttr} hier="-1"/>`);
    }
    const pageFieldsXml = pageFieldEntries.length > 0
      ? `<pageFields count="${pageFieldEntries.length}">${pageFieldEntries.join('')}</pageFields>`
      : '';

    const dataFieldEntries: string[] = [];
    for (const v of pivot.values) {
      const idx = fieldIndexByName.get(v.fieldName);
      if (idx === undefined) continue;
      const label = v.customName?.trim() || defaultPivotValueLabel(v.fieldName, v.aggregation);
      const attrs: string[] = [
        `name="${escapeAttribute(label)}"`,
        `fld="${idx}"`,
        `subtotal="${ooxmlAggregationMap[v.aggregation]}"`,
      ];
      const showAs = v.showValuesAs ? ooxmlShowAsMap[v.showValuesAs] : undefined;
      if (showAs) attrs.push(`showDataAs="${showAs}"`);
      if (v.baseField) {
        const baseIdx = fieldIndexByName.get(v.baseField);
        if (baseIdx !== undefined) attrs.push(`baseField="${baseIdx}"`);
      }
      if (v.baseItem) {
        if (v.baseItem === '(previous)') attrs.push('baseItem="1048832"');
        else if (v.baseItem === '(next)') attrs.push('baseItem="1048833"');
        else if (v.baseField) {
          const baseIdx = fieldIndexByName.get(v.baseField);
          const baseItems = baseIdx !== undefined ? fieldSharedItems[baseIdx] : undefined;
          if (baseItems) {
            const lower = v.baseItem.toLowerCase();
            const itemIdx = baseItems.findIndex(item => sharedItemKey(item).toLowerCase() === lower);
            if (itemIdx >= 0) attrs.push(`baseItem="${itemIdx}"`);
          }
        }
      }
      if (v.numberFormat) {
        const nfId = numberFormatIdOf(v.numberFormat);
        if (nfId > 0) attrs.push(`numFmtId="${nfId}"`);
      }
      dataFieldEntries.push(`<dataField ${attrs.join(' ')}/>`);
    }
    const dataFieldsXml = dataFieldEntries.length > 0
      ? `<dataFields count="${dataFieldEntries.length}">${dataFieldEntries.join('')}</dataFields>`
      : '';

    const isCompact = pivot.reportLayout === 'compact';
    const isOutline = pivot.reportLayout === 'outline';
    const defAttrs: string[] = [
      `xmlns="${spreadsheetNamespace}"`,
      `name="${escapeAttribute(pivot.name)}"`,
      `cacheId="${cacheId}"`,
      'applyNumberFormats="0"',
      'applyBorderFormats="0"',
      'applyFontFormats="0"',
      'applyPatternFormats="0"',
      'applyAlignmentFormats="0"',
      'applyWidthHeightFormats="0"',
      'dataCaption="Values"',
      `compact="${isCompact ? '1' : '0'}"`,
      `compactData="${isCompact ? '1' : '0'}"`,
      `outline="${isCompact || isOutline ? '1' : '0'}"`,
      `outlineData="${isCompact || isOutline ? '1' : '0'}"`,
      `colGrandTotals="${pivot.grandTotals.rows ? '1' : '0'}"`,
      `rowGrandTotals="${pivot.grandTotals.columns ? '1' : '0'}"`,
      `showDrill="${pivot.showButtons === false ? '0' : '1'}"`,
      `showHeaders="${pivot.showFieldHeaders === false ? '0' : '1'}"`,
      `showDropZones="${pivot.showFieldHeaders === false ? '0' : '1'}"`,
      `useAutoFormatting="${pivot.autoFitColumns === false || hasCustomPivotRowHeights ? '0' : '1'}"`,
      'updatedVersion="6"',
      'createdVersion="6"',
      'minRefreshableVersion="3"',
    ];
    if (pivot.valuesInRows) {
      defAttrs.push('dataOnRows="1"');
    }
    if (pivot.emptyCellText) {
      defAttrs.push(`emptyCellText="${escapeAttribute(pivot.emptyCellText)}"`);
      defAttrs.push(`missingCaption="${escapeAttribute(pivot.emptyCellText)}"`);
    }
    if (pivot.rowHeaderCaption?.trim()) {
      defAttrs.push(`rowHeaderCaption="${escapeAttribute(pivot.rowHeaderCaption.trim())}"`);
    }
    if (pivot.colHeaderCaption?.trim()) {
      defAttrs.push(`colHeaderCaption="${escapeAttribute(pivot.colHeaderCaption.trim())}"`);
    }
    defAttrs.push(`preserveFormatting="${pivot.preserveFormatting === false ? '0' : '1'}"`);
    if (pivot.mergeLabels) {
      defAttrs.push('mergeItem="1"');
    }
    if (pivot.compactIndent !== undefined) {
      defAttrs.push(`indent="${Math.max(0, Math.min(127, Math.floor(pivot.compactIndent)))}"`);
    }
    if (pivot.filterLayout === 'overThenDown') {
      defAttrs.push('pageOverThenDown="1"');
    }
    if (pivot.filterFieldsPerColumn !== undefined && pivot.filterFieldsPerColumn > 0) {
      defAttrs.push(`pageWrap="${Math.floor(pivot.filterFieldsPerColumn)}"`);
    }
    if (pivot.showErrorCells !== undefined) {
      defAttrs.push(`showError="${pivot.showErrorCells ? '1' : '0'}"`);
    }
    if (pivot.errorCellText) {
      defAttrs.push(`errorCaption="${escapeAttribute(pivot.errorCellText)}"`);
    }
    if (pivot.showEmptyCells !== undefined) {
      defAttrs.push(`showMissing="${pivot.showEmptyCells ? '1' : '0'}"`);
    }
    if (pivot.useCustomLists === false) {
      defAttrs.push('useCustomLists="0"');
    }
    if (pivot.showTooltips === false) {
      defAttrs.push('showDataTips="0"');
    }
    if (pivot.hideValuesRow) {
      defAttrs.push('hideValuesRow="1"');
    }
    if (pivot.showEmptyLabels === false) {
      defAttrs.push('showEmptyRow="0"');
      defAttrs.push('showEmptyCol="0"');
    }
    if (pivot.fieldListSort === 'alpha') {
      defAttrs.push('fieldListSortAscending="1"');
    }
    if (pivot.printExpandCollapseButtons) {
      defAttrs.push('printDrill="1"');
    }
    if (pivot.repeatRowLabelsOnPrint) {
      defAttrs.push('itemPrintTitles="1"');
    }
    if (pivot.setPrintTitles) {
      defAttrs.push('fieldPrintTitles="1"');
    }
    if (pivot.enableShowDetails === false) {
      defAttrs.push('enableDrill="0"');
    }
    if (pivot.altTextTitle?.trim()) {
      defAttrs.push(`altTextTitle="${escapeAttribute(pivot.altTextTitle.trim())}"`);
    }
    if (pivot.altTextDescription?.trim()) {
      defAttrs.push(`altTextDescription="${escapeAttribute(pivot.altTextDescription.trim())}"`);
    }

    const styleName = toOoxmlPivotStyleName(pivot.style, document.customTableStyles, document.customPivotStyles);
    const styleInfoXml =
      '<pivotTableStyleInfo' +
      (styleName ? ` name="${escapeAttribute(styleName)}"` : '') +
      ` showRowHeaders="${pivot.styleOptions.rowHeaders ? '1' : '0'}"` +
      ` showColHeaders="${pivot.styleOptions.columnHeaders ? '1' : '0'}"` +
      ` showRowStripes="${pivot.styleOptions.bandedRows ? '1' : '0'}"` +
      ` showColStripes="${pivot.styleOptions.bandedColumns ? '1' : '0'}"` +
      ' showLastColumn="1"/>';

    const rowItemsXml = buildAxisItemsXml(
      'rowItems',
      pivot.rows,
      pivot.grandTotals.rows,
      pivot.subtotals,
      pivot.valuesInRows ? pivot.values.length : 0,
      pivot.valuesPosition,
    );
    const colItemsXml = buildAxisItemsXml(
      'colItems',
      pivot.columns,
      pivot.grandTotals.columns,
      'off',
      !pivot.valuesInRows ? pivot.values.length : 0,
      pivot.valuesPosition,
    );

    const labelOpToOoxml: Readonly<Record<string, string>> = {
      equals: 'captionEqual',
      notEquals: 'captionNotEqual',
      beginsWith: 'captionBeginsWith',
      notBeginsWith: 'captionNotBeginsWith',
      endsWith: 'captionEndsWith',
      notEndsWith: 'captionNotEndsWith',
      contains: 'captionContains',
      notContains: 'captionNotContains',
      greaterThan: 'captionGreaterThan',
      greaterThanOrEqual: 'captionGreaterThanOrEqual',
      lessThan: 'captionLessThan',
      lessThanOrEqual: 'captionLessThanOrEqual',
      between: 'captionBetween',
      notBetween: 'captionNotBetween',
    };
    const valueOpToOoxml: Readonly<Record<string, string>> = {
      equals: 'valueEqual',
      notEquals: 'valueNotEqual',
      greaterThan: 'valueGreaterThan',
      greaterThanOrEqual: 'valueGreaterThanOrEqual',
      lessThan: 'valueLessThan',
      lessThanOrEqual: 'valueLessThanOrEqual',
      between: 'valueBetween',
      notBetween: 'valueNotBetween',
    };
    const filterXmlItems: string[] = [];
    let filterIdCounter = 1;
    for (const af of [...pivot.rows, ...pivot.columns]) {
      const fldIdx = fieldIndexByName.get(af.fieldName);
      if (fldIdx === undefined) continue;
      if (af.labelFilter) {
        const lf = af.labelFilter;
        const typeAttr = labelOpToOoxml[lf.op] ?? 'captionContains';
        const cfEls = lf.value2 !== undefined
          ? `<customFilters and="1"><customFilter val="${escapeAttribute(lf.value)}"/><customFilter val="${escapeAttribute(lf.value2)}"/></customFilters>`
          : `<customFilters><customFilter val="${escapeAttribute(lf.value)}"/></customFilters>`;
        filterXmlItems.push(
          `<filter fld="${fldIdx}" type="${typeAttr}" evalOrder="-1" id="${filterIdCounter++}" stringValue1="${escapeAttribute(lf.value)}"${lf.value2 !== undefined ? ` stringValue2="${escapeAttribute(lf.value2)}"` : ''}>` +
          `<autoFilter ref="A1"><filterColumn colId="0">${cfEls}</filterColumn></autoFilter></filter>`,
        );
      }
      if (af.valueFilter) {
        const vf = af.valueFilter;
        const vIdx = Math.max(0, pivot.values.findIndex(v => v.id === vf.valueFieldId));
        if (vf.kind === 'topN') {
          const typeAttr = vf.mode === 'percent' ? 'percent' : vf.mode === 'sum' ? 'sum' : 'count';
          const topAttr = vf.direction === 'bottom' ? ' top="0"' : '';
          filterXmlItems.push(
            `<filter fld="${fldIdx}" type="${typeAttr}" evalOrder="-1" id="${filterIdCounter++}" iMeasureFld="${vIdx}">` +
            `<autoFilter ref="A1"><filterColumn colId="0"><top10${topAttr} val="${vf.count}" filterVal="${vf.count}"/></filterColumn></autoFilter></filter>`,
          );
        } else {
          const typeAttr = valueOpToOoxml[vf.op] ?? 'valueGreaterThan';
          const cfEls = vf.value2 !== undefined
            ? `<customFilters and="1"><customFilter val="${vf.value}"/><customFilter val="${vf.value2}"/></customFilters>`
            : `<customFilters><customFilter val="${vf.value}"/></customFilters>`;
          filterXmlItems.push(
            `<filter fld="${fldIdx}" type="${typeAttr}" evalOrder="-1" id="${filterIdCounter++}" iMeasureFld="${vIdx}">` +
            `<autoFilter ref="A1"><filterColumn colId="0">${cfEls}</filterColumn></autoFilter></filter>`,
          );
        }
      }
    }
    for (const tl of connectedTimelines) {
      if (!tl.startDate || !tl.endDate) continue;
      const fldIdx = fieldIndexByName.get(tl.fieldName);
      if (fldIdx === undefined) continue;
      const startSerial = isoDateToExcelSerial(tl.startDate);
      const endSerial = isoDateToExcelSerial(tl.endDate);
      if (startSerial === undefined || endSerial === undefined) continue;
      const assignedFilterId = filterIdCounter++;
      if (!timelineFilterIdByTimelineId.has(tl.id)) {
        timelineFilterIdByTimelineId.set(tl.id, assignedFilterId);
      }
      filterXmlItems.push(
        `<filter fld="${fldIdx}" type="dateBetween" evalOrder="-1" id="${assignedFilterId}" name="${escapeAttribute(tl.fieldName)}">` +
        `<autoFilter ref="A1"><filterColumn colId="0"><customFilters and="1">` +
        `<customFilter operator="greaterThanOrEqual" val="${startSerial}"/>` +
        `<customFilter operator="lessThanOrEqual" val="${endSerial}"/>` +
        `</customFilters></filterColumn></autoFilter>` +
        `<extLst><ext uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:pivotFilter useWholeDay="1"/></ext></extLst>` +
        `</filter>`,
      );
    }
    const pivotFiltersXml = filterXmlItems.length > 0
      ? `<filters count="${filterXmlItems.length}">${filterXmlItems.join('')}</filters>`
      : '';

    const pivotXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<pivotTableDefinition ${defAttrs.join(' ')}>` +
      `<location ref="${locRef}" firstHeaderRow="${firstHeaderRow}" firstDataRow="${firstDataRow}" firstDataCol="${firstDataCol}"${pageCountAttrs}/>` +
      `<pivotFields count="${allCacheFieldCount}">${pivotFieldsXml}${virtualGroupPivotFieldsXml}${calcPivotFieldsXml}</pivotFields>` +
      rowFieldsXml +
      rowItemsXml +
      colFieldsXml +
      colItemsXml +
      pageFieldsXml +
      dataFieldsXml +
      styleInfoXml +
      pivotFiltersXml +
      '</pivotTableDefinition>';

    const pivotRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<Relationships xmlns="${packageRelationshipNamespace}">` +
      `<Relationship Id="rId1" Type="${pivotCacheDefRelType}" Target="../pivotCache/pivotCacheDefinition${pivotNumber}.xml"/>` +
      '</Relationships>';

    const sharedItemsByField = new Map<string, readonly string[]>();
    resolved.headers.forEach((name, idx) => {
      const inPlaceGroup = promotedBaseFields.has(name)
        ? undefined
        : (pivot.fieldGroups ?? []).find(fg => fg.name === name && fg.baseField === name);
      sharedItemsByField.set(
        name,
        inPlaceGroup
          ? buildGroupItems(inPlaceGroup, fieldSharedItems[idx]!)
          : fieldSharedItems[idx]!.map(sharedItemKey),
      );
    });
    for (const fg of virtualGroups) {
      const baseIdx = fieldIndexByName.get(fg.baseField) ?? 0;
      sharedItemsByField.set(fg.name, buildGroupItems(fg, fieldSharedItems[baseIdx] ?? []));
    }

    const exported: ExportedPivotPart = {
      pivotId: pivot.id,
      pivotNumber,
      cacheId,
      sharedItemsByField,
      targetSheetIndex,
      pivotPath,
      pivotXml,
      pivotRelsPath,
      pivotRelsXml,
      cacheDefPath,
      cacheDefXml,
      cacheDefRelsPath,
      cacheDefRelsXml,
      cacheRecordsPath,
      cacheRecordsXml,
    };
    allPivots.push(exported);
    const list = pivotsBySheetIndex.get(targetSheetIndex);
    if (list) list.push(exported);
    else pivotsBySheetIndex.set(targetSheetIndex, [exported]);
  }

  return { pivotsBySheetIndex, allPivots, hasUnexportablePivots: hasUnexportable, timelineFilterIdByTimelineId };
}
