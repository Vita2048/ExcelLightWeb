import { BlobWriter, TextReader, Uint8ArrayReader, ZipWriter } from '@zip.js/zip.js';
import type { CellRunStyle, CellTextRun } from '../../core/rich-text';
import { isChartSheet, type CellCache, type CellDocument, type CellStyle, type SheetDocument, type WorkbookDocument, type WorkbookName } from '../../core/workbook';
import { maxOutlineLevel } from '../../core/outline';
import { columnLetters } from '../../core/formula-references';
import { validateWorkbook } from '../../core/workbook-validation';
import { PackageException } from '../native';
import {
  buildCommentsVmlXml,
  buildCommentsXml,
  commentsContentType,
  commentsRelType,
  vmlDrawingRelType,
} from './xlsx-comments';
import { writeSheetAutoFilter, writeSortStateXml } from './xlsx-autofilter';
import { writeSheetConditionalFormats } from './xlsx-conditional-formats';
import { writeSheetDataValidations } from './xlsx-data-validations';
import {
  buildWorkbookDrawingsExport,
  drawingContentType,
  drawingRelType,
  type WorkbookDrawingsExport,
} from './xlsx-drawings';
import { buildHyperlinksXml, hyperlinkRelType, type BuiltHyperlinkRelationship } from './xlsx-hyperlinks';
import { hasApproximateInkExport, inkContentType } from './xlsx-ink';
import {
  writeSheetPageSetUpPrXml,
  writeSheetPageSetupXml,
} from './xlsx-page-setup';
import {
  buildChartColorStyleXml,
  buildChartStyleXml,
  chartColorStyleContentType,
  chartColorStyleRelType,
  chartContentType,
  chartExContentType,
  chartStyleContentType,
  chartStyleRelType,
  isExportableOoxmlChart,
} from './xlsx-charts';
import {
  buildWorkbookTablesExport,
  hasUnexportableDefinedNames,
  tableContentType,
  tableRelType,
  writeWorkbookDefinedNamesXml,
  type ExportedTablePart,
  type WorkbookTablesExport,
} from './xlsx-tables';
import {
  buildWorkbookPivotsExport,
  hasUnexportablePivots,
  pivotCacheDefContentType,
  pivotCacheDefRelType,
  pivotCacheRecordsContentType,
  pivotTableContentType,
  pivotTableRelType,
  type ExportedPivotPart,
  type WorkbookPivotsExport,
} from './xlsx-pivots';
import {
  buildWorkbookTimelinesExport,
  timelineCacheContentType,
  timelineCacheRelType,
  timelineContentType,
  timelineRelType,
  timelineSheetExtUri,
  timelineWorkbookExtUri,
  type ExportedTimelinePart,
  type WorkbookTimelinesExport,
} from './xlsx-timelines';
import {
  buildWorkbookSlicersExport,
  slicerCacheContentType,
  slicerCacheRelType,
  slicerContentType,
  slicerRelType,
  slicerSheetExtUri,
  slicerWorkbookExtUri,
  type ExportedSlicerSheetPart,
  type PivotExportSlicerInfo,
  type WorkbookSlicersExport,
} from './xlsx-slicers';
import { writeProtectedRangesXml, writeSheetProtectionXml, writeWorkbookProtectionXml } from './xlsx-protection';
import { writeSheetScenariosXml } from './xlsx-scenarios';
import { writeSheetSparklines } from './xlsx-sparklines';
import { createStyleWriter } from './xlsx-styles';
import { themeContentType, themeRelType, writeWorkbookThemeXml } from './xlsx-theme';
import { escapeAttribute, escapeText } from './xlsx-xml';
import { exchangeCodes, XlsxReport } from './xlsx-report';
import { addXlfnPrefixes, isDynamicArrayFormula, serializeStructuredReferencesForExport } from './xlsx-formulas';
import { sheetMetadataContentType, sheetMetadataRelType, writeDynamicArrayMetadataXml } from './xlsx-metadata';
import { isDataTableAnchor, parseDataTableSource } from '../../core/what-if';

const spreadsheetNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const relationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRelationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';
const workbookContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const worksheetContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const chartsheetContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml';
const chartsheetRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet';
const stylesContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml';
const sharedStringsContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml';
const exportMimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const maxRowPoints = 409;
const maxColumnWidth = 255;

export interface XlsxExport {
  readonly blob: Blob;
  readonly report: XlsxReport;
}

function address(row: number, column: number): string {
  return columnLetters(column) + row;
}

function join(entries: readonly string[]): string {
  return entries.slice(0, 12).join(', ') + (entries.length > 12 ? ` and ${entries.length - 12} more` : '');
}

/** Desktop XlsxExchange.Inspect: reviewable losses before writing an export. */
export function inspectXlsxExport(document: WorkbookDocument): XlsxReport {
  validateWorkbook(document);
  const report = new XlsxReport();
  report.add(exchangeCodes.stableIds, 'Stable sheet and cell ids are not written to XLSX.');
  report.add(exchangeCodes.unevaluatedFormulas,
    'Formula text and stored caches are written. Formulas are not evaluated. Unsupported formula text is not replaced with zero.');
  report.add(exchangeCodes.omittedObjects,
    'Macros are not exported.');
  if (hasUnexportableDefinedNames(document)) {
    report.add(exchangeCodes.definedNames, 'Some workbook named ranges could not be exported to XLSX. Native .exlt retains them.');
  }
  const sheetIds = new Set(document.sheets.map(sheet => sheet.id));
  if (document.names.some(name => name.isTable && (name.area.invalid || !sheetIds.has(name.area.sheetId)))) {
    report.add(exchangeCodes.tables,
      'Some tables with invalid or missing extents were omitted from XLSX. Native .exlt retains definitions.');
  }
  if (hasUnexportablePivots(document)) {
    report.add(exchangeCodes.pivots,
      'Some PivotTable definitions could not be exported to XLSX; materialized header/value cells and number formats are exported. Native .exlt retains live PivotTables.');
  }
  if ((document.charts ?? []).some(chart => !isExportableOoxmlChart(chart))) {
    report.add(exchangeCodes.charts,
      'Charts that cannot be represented as standard 2D OOXML charts are omitted from XLSX export. Native .exlt retains live charts.');
  }
  if (hasApproximateInkExport(document)) {
    report.add(exchangeCodes.ink,
      'Freehand ink effect brushes, pencil texture, or dashed strokes are exported as solid InkML strokes; native .exlt retains full ink styling.');
  }
  if (document.sheets.some(sheet => sheet.cells.some(cell => cell.requiresExternalCalculation))) {
    report.add(exchangeCodes.unsupportedFormulas,
      'Unsupported/legacy array formula sources and caches are retained without evaluation; native .exlt retains external-calculation metadata.');
  }
  report.add(exchangeCodes.pythonSnapshots,
    'Only materialized scalar/table snapshot cells are exported. Python source, bindings, trust and figures are native-only. Export never executes Python.');
  if (document.sheets.some(sheet =>
    (sheet.defaultRowHeight ?? 0) > maxRowPoints / .75 ||
    (sheet.defaultColumnWidth ?? 0) > maxColumnWidth * 7 + 5 ||
    sheet.rows.some(row => (row.size ?? 0) > maxRowPoints / .75) ||
    sheet.columns.some(column => (column.size ?? 0) > maxColumnWidth * 7 + 5))) {
    report.add(exchangeCodes.dimensionLimits,
      'Row heights above 409 points and column widths above 255 characters are clamped for Excel. Native .exlt retains the original dimensions.');
  }
  if (document.sheets.some(sheet => sheet.defaultColumnWidth !== undefined || sheet.columns.some(column => column.size !== undefined))) {
    report.add(exchangeCodes.columnWidth,
      'Column widths use a Calibri 11 / 96-DPI approximation; Excel widths depend on the normal font.');
  }
  report.add(exchangeCodes.cacheFreshness,
    'Stored formula caches may be stale or unverified. Export does not recalculate; Excel is asked to recalculate on open.');
  const missing: string[] = [];
  for (const sheet of document.sheets) {
    for (const cell of sheet.cells) {
      if (cell.content.kind === 'formula' && cell.cache === undefined) {
        missing.push(sheet.name + '!' + address(cell.row, cell.column));
      }
    }
  }
  if (missing.length > 0) {
    report.add(exchangeCodes.missingCache,
      'No cache is stored for ' + join(missing) + '. Export will not invent 0.');
  }
  return report;
}

interface SharedItem {
  readonly value: string;
  readonly runs?: readonly CellTextRun[];
}

function sharedKey(value: string, runs: readonly CellTextRun[] | undefined): string {
  return runs?.length ? 'r:' + JSON.stringify([value, runs]) : 't:' + value;
}

function flagXml(name: string, value: boolean | undefined): string {
  if (value === true) return `<${name}/>`;
  if (value === false) return `<${name} val="0"/>`;
  return '';
}

function runPropertiesXml(style: CellRunStyle | undefined): string {
  if (!style) return '';
  const underline = style.underlineKind === 'singleAccounting' ? '<u val="singleAccounting"/>' :
    style.underlineKind === 'doubleAccounting' ? '<u val="doubleAccounting"/>' :
    style.doubleUnderline ? '<u val="double"/>' :
    style.underline === true ? '<u/>' :
    style.underline === false ? '<u val="none"/>' : '';
  const vertAlign = style.script === 'superscript' ? '<vertAlign val="superscript"/>' :
    style.script === 'subscript' ? '<vertAlign val="subscript"/>' : '';
  const size = style.fontSize !== undefined ? `<sz val="${style.fontSize}"/>` : '';
  const color = style.textRgb ? `<color rgb="FF${style.textRgb}"/>` : '';
  const font = style.fontFamily ? `<rFont val="${escapeAttribute(style.fontFamily)}"/>` : '';
  const body = font + flagXml('b', style.bold) + flagXml('i', style.italic) + flagXml('strike', style.strikethrough) +
    color + size + underline + vertAlign;
  return body ? `<rPr>${body}</rPr>` : '';
}

function runXml(run: CellTextRun): string {
  const preserve = /^\s|\s$/u.test(run.text) ? ' xml:space="preserve"' : '';
  return `<r>${runPropertiesXml(run.style)}<t${preserve}>${escapeText(run.text)}</t></r>`;
}

class SharedStrings {
  readonly #indexes = new Map<string, number>();
  readonly items: SharedItem[] = [];

  index(value: string, runs?: readonly CellTextRun[]): number {
    const key = sharedKey(value, runs);
    const existing = this.#indexes.get(key);
    if (existing !== undefined) return existing;
    const index = this.items.length;
    this.items.push(runs?.length ? { value, runs } : { value });
    this.#indexes.set(key, index);
    return index;
  }

  get xml(): string {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<sst xmlns="${spreadsheetNamespace}" count="${this.items.length}" uniqueCount="${this.items.length}">` +
      this.items.map(item => item.runs?.length
        ? `<si>${item.runs.map(runXml).join('')}</si>`
        : `<si><t${/^\s|\s$/u.test(item.value) ? ' xml:space="preserve"' : ''}>${escapeText(item.value)}</t></si>`).join('') +
      '</sst>';
  }
}

function cacheValue(cache: CellCache): { readonly value: string; readonly type?: string } {
  switch (cache.kind) {
    case 'number':
      return { value: cache.serializedText !== undefined && Number(cache.serializedText) === cache.value
        ? cache.serializedText : String(cache.value) };
    case 'boolean':
      return { value: cache.value ? '1' : '0', type: 'b' };
    case 'text':
      return { value: escapeText(cache.value), type: 'str' };
    case 'error':
      return { value: escapeText(cache.value), type: 'e' };
  }
}

function cellXml(cell: CellDocument, styleIndex: number, strings: SharedStrings, report: XlsxReport,
  exportState: { hasDynamicArrays: boolean },
  tables: readonly WorkbookName[],
  sheetId: string): string {
  const reference = address(cell.row, cell.column);
  const style = cell.style !== undefined ? ` s="${styleIndex}"` : '';
  const content = cell.content;
  if (content.kind === 'formula') {
    const rawFormula = content.source.startsWith('=') ? content.source.slice(1) : content.source;
    const ooxmlFormula = addXlfnPrefixes(
      serializeStructuredReferencesForExport(rawFormula, tables, sheetId, cell.row, cell.column),
    );
    const cseExtent = content.arrayExtent;
    const isDynamic = cseExtent === undefined && !cell.requiresExternalCalculation &&
      (cell.spillExtent !== undefined || isDynamicArrayFormula(content.source));
    let formula: string;
    let cmAttr = '';
    if (cseExtent !== undefined && isDataTableAnchor(cell)) {
      const inputs = parseDataTableSource(content.source)!;
      const ref = cseExtent.rows * cseExtent.columns > 1
        ? `${reference}:${address(cell.row + cseExtent.rows - 1, cell.column + cseExtent.columns - 1)}`
        : reference;
      if (inputs.rowInput && inputs.columnInput) {
        formula = `<f t="dataTable" ref="${ref}" dt2D="1" dtr="1" r1="${inputs.rowInput}" r2="${inputs.columnInput}"/>`;
      } else if (inputs.rowInput) {
        formula = `<f t="dataTable" ref="${ref}" dtr="1" r1="${inputs.rowInput}"/>`;
      } else {
        formula = `<f t="dataTable" ref="${ref}" r1="${inputs.columnInput}"/>`;
      }
    } else if (cseExtent !== undefined) {
      const ref = cseExtent.rows * cseExtent.columns > 1
        ? `${reference}:${address(cell.row + cseExtent.rows - 1, cell.column + cseExtent.columns - 1)}`
        : reference;
      formula = `<f t="array" ref="${ref}">${escapeText(ooxmlFormula)}</f>`;
    } else if (isDynamic) {
      exportState.hasDynamicArrays = true;
      cmAttr = ' cm="1"';
      const ref = cell.spillExtent && cell.spillExtent.rows * cell.spillExtent.columns > 1
        ? `${reference}:${address(cell.row + cell.spillExtent.rows - 1, cell.column + cell.spillExtent.columns - 1)}`
        : reference;
      formula = `<f t="array" ref="${ref}">${escapeText(ooxmlFormula)}</f>`;
    } else {
      formula = `<f>${escapeText(ooxmlFormula)}</f>`;
    }
    if (!cell.cache) return `<c r="${reference}"${style}${cmAttr}>${formula}</c>`;
    const cache = cacheValue(cell.cache);
    return `<c r="${reference}"${style}${cmAttr}${cache.type ? ` t="${cache.type}"` : ''}>${formula}` +
      `<v>${cache.value}</v></c>`;
  }
  if (content.kind === 'python') {
    report.add(exchangeCodes.pythonSnapshots,
      'Only materialized scalar/table snapshot cells are exported. Python source, bindings, trust and figures are native-only. Export never executes Python.');
    if (!cell.cache) return `<c r="${reference}"${style}/>`;
    const cache = cell.cache;
    if (cache.kind === 'text') return `<c r="${reference}"${style} t="s"><v>${strings.index(cache.value)}</v></c>`;
    const value = cacheValue(cache);
    return `<c r="${reference}"${style}${value.type ? ` t="${value.type}"` : ''}><v>${value.value}</v></c>`;
  }
  switch (content.kind) {
    case 'blank':
      if (cell.spillKind === 'formula' && cell.cache !== undefined) {
        const value = cacheValue(cell.cache);
        return `<c r="${reference}"${style}${value.type ? ` t="${value.type}"` : ''}><v>${value.value}</v></c>`;
      }
      if (cell.cache?.kind === 'error') {
        return `<c r="${reference}"${style} t="e"><v>${escapeText(cell.cache.value)}</v></c>`;
      }
      return `<c r="${reference}"${style}/>`;
    case 'number':
      return `<c r="${reference}"${style}><v>${String(content.value)}</v></c>`;
    case 'boolean':
      return `<c r="${reference}"${style} t="b"><v>${content.value ? '1' : '0'}</v></c>`;
    case 'text': {
      if (cell.spillKind === 'formula') {
        return `<c r="${reference}"${style} t="str"><v>${escapeText(content.value)}</v></c>`;
      }
      const runs = cell.richText?.length && cell.richText.map(run => run.text).join('') === content.value
        ? cell.richText
        : undefined;
      if (cell.richText?.length && runs === undefined) {
        report.add(exchangeCodes.richText, 'Rich-text runs that do not match the cell text were omitted.');
      }
      return `<c r="${reference}"${style} t="s"><v>${strings.index(content.value, runs)}</v></c>`;
    }
  }
}

function paneXml(sheet: SheetDocument): string {
  const { rows, columns } = sheet.frozenPanes;
  const viewMode = sheet.pageSetup?.viewMode;
  const viewAttr = viewMode === 'pageLayout' || viewMode === 'pageBreakPreview' ? ` view="${viewMode}"` : '';
  const rawZoom = sheet.pageSetup?.zoomScale;
  const zoomAttr = rawZoom !== undefined && Number.isInteger(rawZoom) && rawZoom >= 10 && rawZoom <= 400 && rawZoom !== 100
    ? ` zoomScale="${rawZoom}"`
    : '';
  const gridAttr = sheet.pageSetup?.showGridlines === false ? ' showGridLines="0"' : '';
  const headersAttr = sheet.pageSetup?.showRowColHeaders === false ? ' showRowColHeaders="0"' : '';
  const formulasAttr = sheet.pageSetup?.showFormulas === true ? ' showFormulas="1"' : '';
  const attrs = `${viewAttr}${zoomAttr}${gridAttr}${headersAttr}${formulasAttr}`;
  if (rows === 0 && columns === 0) return `<sheetView${attrs} workbookViewId="0"/>`;
  const activePane = rows > 0 && columns > 0 ? 'bottomRight' : rows > 0 ? 'bottomLeft' : 'topRight';
  return `<sheetView${attrs} workbookViewId="0"><pane${columns > 0 ? ` xSplit="${columns}"` : ''}` +
    `${rows > 0 ? ` ySplit="${rows}"` : ''} topLeftCell="${address(rows + 1, columns + 1)}"` +
    ` activePane="${activePane}" state="frozen"/></sheetView>`;
}

function worksheetXml(sheet: SheetDocument, styleIndexes: (style: CellStyle | undefined) => number,
  dxfIndexOf: (style: CellStyle) => number, strings: SharedStrings, report: XlsxReport,
  exportState: { hasDynamicArrays: boolean },
  hasDrawing: boolean,
  sheetTables: readonly ExportedTablePart[],
  sheetPivots: readonly ExportedPivotPart[],
  sheetTimelines: readonly ExportedTimelinePart[],
  sheetSlicerPart: ExportedSlicerSheetPart | undefined,
  allTables: readonly WorkbookName[]): {
    readonly xml: string;
    readonly hyperlinkRels: readonly BuiltHyperlinkRelationship[];
    readonly tableRels: readonly { readonly id: string; readonly target: string }[];
    readonly pivotRels: readonly { readonly id: string; readonly target: string }[];
    readonly timelineRels: readonly { readonly id: string; readonly target: string }[];
    readonly slicerRel?: { readonly id: string; readonly target: string };
    readonly drawingRId?: string;
  } {
  const dimensionRows = new Map(sheet.rows.map(row => [row.index, row]));
  const dimensionColumns = new Map(sheet.columns.map(column => [column.index, column]));
  const cellsByRow = new Map<number, CellDocument[]>();
  let maxRow = 1;
  let maxColumn = 1;
  for (const cell of sheet.cells) {
    const group = cellsByRow.get(cell.row);
    if (group) group.push(cell); else cellsByRow.set(cell.row, [cell]);
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.column > maxColumn) maxColumn = cell.column;
  }
  const rowIndexes = new Set<number>([...cellsByRow.keys(), ...dimensionRows.keys()]);
  const rowsXml = [...rowIndexes].sort((left, right) => left - right).map(index => {
    const dimension = dimensionRows.get(index);
    const attributes: string[] = [`r="${index}"`];
    if (dimension?.size !== undefined) {
      attributes.push(`ht="${Math.min(maxRowPoints, dimension.size * .75)}"`, 'customHeight="1"');
    }
    if (dimension?.hidden) attributes.push('hidden="1"');
    if (dimension?.outlineLevel !== undefined && dimension.outlineLevel >= 1) {
      attributes.push(`outlineLevel="${dimension.outlineLevel}"`);
    }
    if (dimension?.collapsed) attributes.push('collapsed="1"');
    if (dimension?.style !== undefined) {
      attributes.push(`s="${styleIndexes(dimension.style)}"`, 'customFormat="1"');
    }
    const rowCells = (cellsByRow.get(index) ?? [])
      .sort((left, right) => left.column - right.column)
      .map(cell => {
        let exportStyle = cell.style;
        if (cell.spillKind === 'pivot' && sheetPivots.length > 0 && exportStyle) {
          const {
            fillRgb: _fillRgb,
            fillTheme: _fillTheme,
            fillDetails: _fillDetails,
            borderDetails: _borderDetails,
            ...restStyle
          } = exportStyle;
          exportStyle = Object.keys(restStyle).length > 0 ? restStyle : undefined;
        }
        return cellXml(cell, styleIndexes(exportStyle), strings, report, exportState, allTables, sheet.id);
      }).join('');
    return `<row ${attributes.join(' ')}>${rowCells}</row>`;
  }).join('');

  const colGroups: {
    min: number; max: number; width?: number; hidden: boolean;
    styleIndex?: number; outlineLevel?: number; collapsed: boolean;
  }[] = [];
  for (const column of [...dimensionColumns.values()].sort((left, right) => left.index - right.index)) {
    const width = column.size === undefined ? undefined :
      Math.min(maxColumnWidth, column.size < 12 ? column.size / 12 : (column.size - 5) / 7);
    const hidden = !!column.hidden;
    const styleIndex = column.style !== undefined ? styleIndexes(column.style) : undefined;
    const outlineLevel = column.outlineLevel;
    const collapsed = !!column.collapsed;
    const prev = colGroups.at(-1);
    if (prev && column.index === prev.max + 1 && prev.width === width && prev.hidden === hidden &&
      prev.styleIndex === styleIndex && prev.outlineLevel === outlineLevel && prev.collapsed === collapsed) {
      prev.max = column.index;
    } else {
      colGroups.push({
        min: column.index,
        max: column.index,
        ...(width !== undefined ? { width } : {}),
        hidden,
        ...(styleIndex !== undefined ? { styleIndex } : {}),
        ...(outlineLevel !== undefined ? { outlineLevel } : {}),
        collapsed,
      });
    }
  }
  const columnsXml = colGroups.map(group =>
    `<col min="${group.min}" max="${group.max}"` +
    (group.width !== undefined ? ` width="${group.width}" customWidth="1"` : '') +
    (group.hidden ? ' hidden="1"' : '') +
    (group.styleIndex !== undefined ? ` style="${group.styleIndex}"` : '') +
    (group.outlineLevel !== undefined && group.outlineLevel >= 1 ? ` outlineLevel="${group.outlineLevel}"` : '') +
    (group.collapsed ? ' collapsed="1"' : '') + '/>',
  ).join('');

  for (const row of sheet.rows) if (row.index > maxRow) maxRow = row.index;
  for (const column of sheet.columns) if (column.index > maxColumn) maxColumn = column.index;
  for (const link of sheet.hyperlinks ?? []) {
    if (link.row > maxRow) maxRow = link.row;
    if (link.column > maxColumn) maxColumn = link.column;
  }
  for (const group of sheet.sparklineGroups ?? []) {
    for (const item of group.sparklines) {
      if (item.location.row > maxRow) maxRow = item.location.row;
      if (item.location.column > maxColumn) maxColumn = item.location.column;
    }
  }
  for (const table of sheetTables) {
    const endRow = table.area.row + table.area.rows - 1;
    const endCol = table.area.column + table.area.columns - 1;
    if (endRow > maxRow) maxRow = endRow;
    if (endCol > maxColumn) maxColumn = endCol;
  }
  const merges = sheet.merges.map(merge => `<mergeCell ref="${address(merge.row, merge.column)}:` +
    `${address(merge.row + merge.rows - 1, merge.column + merge.columns - 1)}"/>`).join('');
  const tableOwnsFilter = sheetTables.some(table => table.ownsSheetFilter);
  const autoFilterXml = tableOwnsFilter ? '' : writeSheetAutoFilter(sheet, dxfIndexOf);
  const sortStateXml = !autoFilterXml && sheet.sortState && sheet.sortState.levels.length > 0
    ? writeSortStateXml(
        sheet.sortState.header && sheet.sortState.range.rows > 1
          ? {
              row: sheet.sortState.range.row + 1,
              column: sheet.sortState.range.column,
              rows: sheet.sortState.range.rows - 1,
              columns: sheet.sortState.range.columns,
            }
          : sheet.sortState.range,
        sheet.sortState.levels,
        sheet.sortState.caseSensitive,
        dxfIndexOf,
      )
    : '';
  const { standardXml, extXml: cfExtXml } = writeSheetConditionalFormats(sheet, dxfIndexOf);
  const { standardXml: dvStandardXml, extXml: dvExtXml } = writeSheetDataValidations(sheet);
  const sparklineExtXml = writeSheetSparklines(sheet);

  const hasComments = (sheet.comments?.length ?? 0) > 0;
  const legacyDrawingXml = hasComments ? '<legacyDrawing r:id="rId1"/>' : '';
  let nextRelId = hasComments ? 3 : 1;
  const drawingRId = hasDrawing ? `rId${nextRelId++}` : undefined;
  const drawingXml = drawingRId ? `<drawing r:id="${drawingRId}"/>` : '';
  const { xml: hyperlinksXml, relationships: hyperlinkRels } = buildHyperlinksXml(
    sheet.hyperlinks,
    nextRelId,
  );
  nextRelId += hyperlinkRels.length;
  const tableRels = sheetTables.map(table => ({
    id: `rId${nextRelId++}`,
    target: `../tables/table${table.tableNumber}.xml`,
  }));
  const pivotRels = sheetPivots.map(pivot => ({
    id: `rId${nextRelId++}`,
    target: `../pivotTables/pivotTable${pivot.pivotNumber}.xml`,
  }));
  const timelineRels = sheetTimelines.map(tl => ({
    id: `rId${nextRelId++}`,
    target: `../timelines/timeline${tl.timelineNumber}.xml`,
  }));
  const slicerRel = sheetSlicerPart
    ? { id: `rId${nextRelId++}`, target: `../slicers/slicer${sheetSlicerPart.partNumber}.xml` }
    : undefined;
  const slicerExtXml = slicerRel
    ? `<ext uri="${slicerSheetExtUri}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">` +
      `<x14:slicerList><x14:slicer r:id="${slicerRel.id}"/></x14:slicerList></ext>`
    : '';
  const timelineExtXml = timelineRels.length > 0
    ? `<ext uri="${timelineSheetExtUri}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">` +
      `<x15:timelineRefs>${timelineRels.map(r => `<x15:timelineRef r:id="${r.id}"/>`).join('')}</x15:timelineRefs></ext>`
    : '';
  const combinedExt = cfExtXml + sparklineExtXml + dvExtXml + slicerExtXml + timelineExtXml;
  const extLstXml = combinedExt ? `<extLst>${combinedExt}</extLst>` : '';
  const tablePartsXml = tableRels.length > 0
    ? `<tableParts count="${tableRels.length}">${tableRels.map(rel => `<tablePart r:id="${rel.id}"/>`).join('')}</tableParts>`
    : '';

  const maxRowLevel = maxOutlineLevel(sheet.rows);
  const maxColLevel = maxOutlineLevel(sheet.columns);
  const hasOutlinePr = sheet.outline?.summaryBelow === false || sheet.outline?.summaryRight === false;
  const outlinePrXml = hasOutlinePr
    ? `<outlinePr` +
      (sheet.outline?.summaryBelow === false ? ' summaryBelow="0"' : '') +
      (sheet.outline?.summaryRight === false ? ' summaryRight="0"' : '') +
      '/>'
    : '';
  const tabColorXml = sheet.tabColor ? `<tabColor rgb="FF${sheet.tabColor}"/>` : '';
  const pageSetUpPrXml = writeSheetPageSetUpPrXml(sheet.pageSetup);
  const sheetPrInner = tabColorXml + outlinePrXml + pageSetUpPrXml;
  const sheetPrXml = sheetPrInner ? `<sheetPr>${sheetPrInner}</sheetPr>` : '';
  const pageSetupXml = writeSheetPageSetupXml(sheet.pageSetup);
  const sheetProtectionXml = writeSheetProtectionXml(sheet.protection);
  const protectedRangesXml = writeProtectedRangesXml(sheet.protectedRanges);
  const scenariosXml = writeSheetScenariosXml(sheet);

  const effectiveDefaultRowPx = sheet.defaultRowHeight ?? 26;
  const effectiveDefaultColPx = sheet.defaultColumnWidth ?? 96;
  const defaultRowPoints = Math.min(maxRowPoints, effectiveDefaultRowPx * .75);
  const defaultColChars = Math.min(
    maxColumnWidth,
    effectiveDefaultColPx < 12 ? effectiveDefaultColPx / 12 : (effectiveDefaultColPx - 5) / 7,
  );
  const isCustomDefaultRowHeight = defaultRowPoints < 14 || defaultRowPoints > 15.75;
  const isCustomDefaultColWidth = Math.abs(effectiveDefaultColPx - 64) > .5;
  const sheetFormatPrXml = `<sheetFormatPr defaultRowHeight="${defaultRowPoints}"` +
    (isCustomDefaultRowHeight ? ' customHeight="1"' : '') +
    (isCustomDefaultColWidth ? ` defaultColWidth="${defaultColChars}"` : '') +
    (maxRowLevel > 0 ? ` outlineLevelRow="${maxRowLevel}"` : '') +
    (maxColLevel > 0 ? ` outlineLevelCol="${maxColLevel}"` : '') + '/>';
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<worksheet xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}">` +
    sheetPrXml +
    `<dimension ref="A1:${address(maxRow, maxColumn)}"/>` +
    `<sheetViews>${paneXml(sheet)}</sheetViews>` +
    sheetFormatPrXml +
    (columnsXml ? `<cols>${columnsXml}</cols>` : '') +
    `<sheetData>${rowsXml}</sheetData>` +
    sheetProtectionXml +
    protectedRangesXml +
    scenariosXml +
    autoFilterXml +
    sortStateXml +
    (merges ? `<mergeCells count="${sheet.merges.length}">${merges}</mergeCells>` : '') +
    standardXml +
    dvStandardXml +
    hyperlinksXml +
    pageSetupXml +
    drawingXml +
    legacyDrawingXml +
    tablePartsXml +
    extLstXml +
    '</worksheet>';
  return { xml, hyperlinkRels, tableRels, pivotRels, timelineRels, ...(slicerRel && { slicerRel }), ...(drawingRId && { drawingRId }) };
}

interface ExportSheetPartRef {
  readonly sheet: SheetDocument;
  readonly isChart: boolean;
  readonly partNum: number;
  readonly partPath: string;
  readonly relTarget: string;
  readonly relsPath: string;
}

function buildSheetPartRefs(sheets: readonly SheetDocument[]): readonly ExportSheetPartRef[] {
  let wsNum = 0;
  let csNum = 0;
  return sheets.map(sheet => {
    const isChart = isChartSheet(sheet);
    if (isChart) {
      csNum += 1;
      return {
        sheet,
        isChart: true,
        partNum: csNum,
        partPath: `xl/chartsheets/sheet${csNum}.xml`,
        relTarget: `chartsheets/sheet${csNum}.xml`,
        relsPath: `xl/chartsheets/_rels/sheet${csNum}.xml.rels`,
      };
    }
    wsNum += 1;
    return {
      sheet,
      isChart: false,
      partNum: wsNum,
      partPath: `xl/worksheets/sheet${wsNum}.xml`,
      relTarget: `worksheets/sheet${wsNum}.xml`,
      relsPath: `xl/worksheets/_rels/sheet${wsNum}.xml.rels`,
    };
  });
}

function chartsheetXml(sheet: SheetDocument, hasDrawing: boolean): string {
  const sheetPr = sheet.tabColor
    ? `<sheetPr><tabColor rgb="FF${sheet.tabColor}"/></sheetPr>`
    : '<sheetPr/>';
  const m = sheet.pageSetup?.margins;
  const pageMargins = `<pageMargins left="${m?.left ?? 0.7}" right="${m?.right ?? 0.7}" top="${m?.top ?? 0.75}" bottom="${m?.bottom ?? 0.75}" header="${m?.header ?? 0.3}" footer="${m?.footer ?? 0.3}"/>`;
  const orientation = sheet.pageSetup?.orientation;
  const pageSetupXml = orientation === 'portrait' || orientation === 'landscape'
    ? `<pageSetup orientation="${orientation}"/>`
    : '';
  const drawingXml = hasDrawing ? '<drawing r:id="rId1"/>' : '';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<chartsheet xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}">` +
    sheetPr +
    '<sheetViews><sheetView zoomScale="100" workbookViewId="0" zoomToFit="1"/></sheetViews>' +
    pageMargins +
    pageSetupXml +
    drawingXml +
    '</chartsheet>';
}

function contentTypesXml(
  sheetRefs: readonly ExportSheetPartRef[],
  hasSharedStrings: boolean,
  hasDynamicArrays: boolean,
  commentSheetIndexes: readonly number[],
  drawingsExport: WorkbookDrawingsExport,
  tablesExport: WorkbookTablesExport,
  pivotsExport: WorkbookPivotsExport,
  timelinesExport: WorkbookTimelinesExport,
  slicersExport: WorkbookSlicersExport,
  extraDrawingPaths: readonly string[],
): string {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    (commentSheetIndexes.length > 0
      ? '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
      : '') +
    drawingsExport.mediaExtensions.map(m =>
      `<Default Extension="${escapeAttribute(m.extension)}" ContentType="${escapeAttribute(m.mimeType)}"/>`).join('') +
    `<Override PartName="/xl/workbook.xml" ContentType="${workbookContentType}"/>` +
    `<Override PartName="/xl/styles.xml" ContentType="${stylesContentType}"/>` +
    `<Override PartName="/xl/theme/theme1.xml" ContentType="${themeContentType}"/>` +
    (hasSharedStrings ? `<Override PartName="/xl/sharedStrings.xml" ContentType="${sharedStringsContentType}"/>` : '') +
    (hasDynamicArrays ? `<Override PartName="/xl/metadata.xml" ContentType="${sheetMetadataContentType}"/>` : '') +
    sheetRefs.map(ref =>
      `<Override PartName="/${ref.partPath}" ContentType="${ref.isChart ? chartsheetContentType : worksheetContentType}"/>`).join('') +
    commentSheetIndexes.map(sheetNum =>
      `<Override PartName="/xl/comments${sheetNum}.xml" ContentType="${commentsContentType}"/>`).join('') +
    tablesExport.allTables.map(table =>
      `<Override PartName="/${escapeAttribute(table.path)}" ContentType="${tableContentType}"/>`).join('') +
    pivotsExport.allPivots.map(pivot =>
      `<Override PartName="/${escapeAttribute(pivot.pivotPath)}" ContentType="${pivotTableContentType}"/>` +
      `<Override PartName="/${escapeAttribute(pivot.cacheDefPath)}" ContentType="${pivotCacheDefContentType}"/>` +
      `<Override PartName="/${escapeAttribute(pivot.cacheRecordsPath)}" ContentType="${pivotCacheRecordsContentType}"/>`).join('') +
    timelinesExport.allTimelines.map(tl =>
      `<Override PartName="/${escapeAttribute(tl.timelinePath)}" ContentType="${timelineContentType}"/>` +
      `<Override PartName="/${escapeAttribute(tl.cachePath)}" ContentType="${timelineCacheContentType}"/>`).join('') +
    slicersExport.sheetParts.map(sp =>
      `<Override PartName="/${escapeAttribute(sp.slicerPath)}" ContentType="${slicerContentType}"/>`).join('') +
    slicersExport.caches.map(sc =>
      `<Override PartName="/${escapeAttribute(sc.cachePath)}" ContentType="${slicerCacheContentType}"/>`).join('') +
    drawingsExport.sheetDrawings.map(d =>
      `<Override PartName="/${escapeAttribute(d.drawingPath)}" ContentType="${drawingContentType}"/>`).join('') +
    extraDrawingPaths.map(p =>
      `<Override PartName="/${escapeAttribute(p)}" ContentType="${drawingContentType}"/>`).join('') +
    drawingsExport.chartParts.map(chart => {
      const base = `<Override PartName="/${escapeAttribute(chart.path)}" ContentType="${chart.isChartEx ? chartExContentType : chartContentType}"/>`;
      if (!chart.isChartEx) return base;
      const num = /(\d+)\.xml$/i.exec(chart.path)?.[1] ?? '1';
      return (
        base +
        `<Override PartName="/xl/charts/style${num}.xml" ContentType="${chartStyleContentType}"/>` +
        `<Override PartName="/xl/charts/colors${num}.xml" ContentType="${chartColorStyleContentType}"/>`
      );
    }).join('') +
    drawingsExport.inkParts.map(ink =>
      `<Override PartName="/${escapeAttribute(ink.path)}" ContentType="${inkContentType}"/>`).join('') +
    '</Types>';
}

function workbookXml(
  document: WorkbookDocument,
  pivotCacheRels: readonly { readonly cacheId: number; readonly rId: string }[],
  slicerCacheRIds: readonly string[],
  timelineCacheRIds: readonly string[],
  extraCacheNames: readonly string[],
): string {
  const pivotCachesXml = pivotCacheRels.length > 0
    ? `<pivotCaches>${pivotCacheRels.map(p => `<pivotCache cacheId="${p.cacheId}" r:id="${p.rId}"/>`).join('')}</pivotCaches>`
    : '';
  const slicerExtXml = slicerCacheRIds.length > 0
    ? `<ext uri="${slicerWorkbookExtUri}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">` +
      `<x14:slicerCaches>${slicerCacheRIds.map(rId => `<x14:slicerCache r:id="${rId}"/>`).join('')}</x14:slicerCaches>` +
      `</ext>`
    : '';
  const timelineExtXml = timelineCacheRIds.length > 0
    ? `<ext uri="${timelineWorkbookExtUri}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">` +
      `<x15:timelineCacheRefs>${timelineCacheRIds.map(rId => `<x15:timelineCacheRef r:id="${rId}"/>`).join('')}</x15:timelineCacheRefs>` +
      `</ext>`
    : '';
  const extLstXml = slicerExtXml || timelineExtXml ? `<extLst>${slicerExtXml}${timelineExtXml}</extLst>` : '';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<workbook xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}">` +
    `<workbookPr date1904="${document.dateSystem === '1904' ? '1' : '0'}"/>` +
    writeWorkbookProtectionXml(document.protection) +
    '<bookViews><workbookView activeTab="0"/></bookViews><sheets>' +
    document.sheets.map((sheet, index) =>
      `<sheet name="${escapeAttribute(sheet.name)}" sheetId="${index + 1}"${sheet.hidden ? ' state="hidden"' : ''} r:id="rId${index + 1}"/>`).join('') +
    '</sheets>' +
    writeWorkbookDefinedNamesXml(document, extraCacheNames) +
    (document.calculationMode === 'automaticNoTable'
      ? '<calcPr calcId="0" calcMode="autoNoTable" fullCalcOnLoad="1"/>'
      : document.calculationMode === 'manual'
        ? '<calcPr calcId="0" calcMode="manual"/>'
        : '<calcPr calcId="0" fullCalcOnLoad="1"/>') +
    pivotCachesXml +
    extLstXml +
    '</workbook>';
}

function relationships(
  sheetRefs: readonly ExportSheetPartRef[],
  hasSharedStrings: boolean,
  hasDynamicArrays: boolean,
  pivotsExport: WorkbookPivotsExport,
  slicersExport: WorkbookSlicersExport,
  timelinesExport: WorkbookTimelinesExport,
): {
  readonly xml: string;
  readonly pivotCacheRels: readonly { readonly cacheId: number; readonly rId: string }[];
  readonly slicerCacheRIds: readonly string[];
  readonly timelineCacheRIds: readonly string[];
} {
  let id = sheetRefs.length + 1;
  const extra: string[] = [
    `<Relationship Id="rId${id++}" Type="${relationshipNamespace}/styles" Target="styles.xml"/>`,
    `<Relationship Id="rId${id++}" Type="${themeRelType}" Target="theme/theme1.xml"/>`,
  ];
  if (hasSharedStrings) {
    extra.push(`<Relationship Id="rId${id++}" Type="${relationshipNamespace}/sharedStrings" Target="sharedStrings.xml"/>`);
  }
  if (hasDynamicArrays) {
    extra.push(`<Relationship Id="rId${id++}" Type="${sheetMetadataRelType}" Target="metadata.xml"/>`);
  }
  const pivotCacheRels: { readonly cacheId: number; readonly rId: string }[] = [];
  for (const pivot of pivotsExport.allPivots) {
    const rId = `rId${id++}`;
    pivotCacheRels.push({ cacheId: pivot.cacheId, rId });
    extra.push(`<Relationship Id="${rId}" Type="${pivotCacheDefRelType}" Target="pivotCache/pivotCacheDefinition${pivot.pivotNumber}.xml"/>`);
  }
  const slicerCacheRIds: string[] = [];
  for (const sc of slicersExport.caches) {
    const rId = `rId${id++}`;
    slicerCacheRIds.push(rId);
    extra.push(`<Relationship Id="${rId}" Type="${slicerCacheRelType}" Target="slicerCaches/slicerCache${sc.cacheNumber}.xml"/>`);
  }
  const timelineCacheRIds: string[] = [];
  for (const tl of timelinesExport.allTimelines) {
    const rId = `rId${id++}`;
    timelineCacheRIds.push(rId);
    extra.push(`<Relationship Id="${rId}" Type="${timelineCacheRelType}" Target="timelineCaches/timelineCacheDefinition${tl.timelineNumber}.xml"/>`);
  }
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<Relationships xmlns="${packageRelationshipNamespace}">` +
    sheetRefs.map((ref, index) =>
      `<Relationship Id="rId${index + 1}" Type="${ref.isChart ? chartsheetRelType : `${relationshipNamespace}/worksheet`}" Target="${ref.relTarget}"/>`).join('') +
    extra.join('') + '</Relationships>';
  return { xml, pivotCacheRels, slicerCacheRIds, timelineCacheRIds };
}

export async function writeXlsx(document: WorkbookDocument): Promise<XlsxExport> {
  validateWorkbook(document);
  const report = inspectXlsxExport(document);
  const styles = createStyleWriter(document.theme, document.defaultFontFamily, document.defaultFontSize);
  const strings = new SharedStrings();
  const exportState = { hasDynamicArrays: false };
  const allTables = document.names.filter(entry => entry.isTable);
  const tablesExport = buildWorkbookTablesExport(document, dxf => styles.dxfIndexOf(dxf));
  styles.registerTableStyles(
    document.customTableStyles,
    document.defaultTableStyle,
    document.customPivotStyles,
    document.defaultPivotStyle,
  );
  styles.registerCellStyles(document.customCellStyles);
  const pivotsExport = buildWorkbookPivotsExport(document, fmt => styles.numberFormatIdOf(fmt));
  const pivotCacheIdByPivotId = new Map(pivotsExport.allPivots.map(p => [p.pivotId, p.cacheId]));
  const pivotSlicerInfoByPivotId = new Map<string, PivotExportSlicerInfo>(
    pivotsExport.allPivots.map(p => [p.pivotId, { cacheId: p.cacheId, sharedItemsByField: p.sharedItemsByField }]),
  );
  // Deduplicate slicer and timeline names per sheet so Excel never sees colliding graphicFrame/slicer/timeline names.
  const slicerNameOverrides = new Map<string, string>();
  const timelineNameOverrides = new Map<string, string>();
  const usedNamesBySheet = new Map<string, Set<string>>();
  const reserveFilterName = (sheetId: string, rawName: string): string => {
    let used = usedNamesBySheet.get(sheetId);
    if (!used) {
      used = new Set<string>();
      usedNamesBySheet.set(sheetId, used);
    }
    let candidate = rawName;
    let suffix = 1;
    while (used.has(candidate.toLowerCase())) {
      candidate = `${rawName} ${suffix++}`;
    }
    used.add(candidate.toLowerCase());
    return candidate;
  };
  for (const s of document.slicers ?? []) {
    const unique = reserveFilterName(s.sheetId, s.name);
    if (unique !== s.name) slicerNameOverrides.set(s.id, unique);
  }
  for (const tl of document.timelines ?? []) {
    const unique = reserveFilterName(tl.sheetId, tl.name);
    if (unique !== tl.name) timelineNameOverrides.set(tl.id, unique);
  }
  const slicersExport = buildWorkbookSlicersExport(document, pivotSlicerInfoByPivotId, slicerNameOverrides);
  const timelinesExport = buildWorkbookTimelinesExport(document, pivotCacheIdByPivotId, timelineNameOverrides);
  const drawingsExport = buildWorkbookDrawingsExport(document, slicerNameOverrides, timelineNameOverrides);
  const drawingBySheetIndex = new Map(drawingsExport.sheetDrawings.map(d => [d.sheetIndex, d]));
  const sheetRefs = buildSheetPartRefs(document.sheets);
  const sheets = document.sheets.map((sheet, index) =>
    isChartSheet(sheet)
      ? null
      : worksheetXml(
          sheet,
          style => styles.indexOf(style),
          dxf => styles.dxfIndexOf(dxf),
          strings,
          report,
          exportState,
          drawingBySheetIndex.has(index),
          tablesExport.tablesBySheetIndex.get(index) ?? [],
          pivotsExport.pivotsBySheetIndex.get(index) ?? [],
          timelinesExport.bySheetId.get(sheet.id) ?? [],
          slicersExport.bySheetId.get(sheet.id),
          allTables,
        ));
  const hasSharedStrings = strings.items.length > 0;
  const wbRels = relationships(sheetRefs, hasSharedStrings, exportState.hasDynamicArrays, pivotsExport, slicersExport, timelinesExport);
  const commentSheetIndexes = sheetRefs
    .filter(ref => !ref.isChart && ref.sheet.comments?.length)
    .map(ref => ref.partNum);
  const extraDrawingPaths: readonly string[] = [];

  const writer = new ZipWriter(new BlobWriter(exportMimeType), { useWebWorkers: false, zip64: false });
  try {
    await writer.add('[Content_Types].xml', new TextReader(
      contentTypesXml(sheetRefs, hasSharedStrings, exportState.hasDynamicArrays, commentSheetIndexes, drawingsExport, tablesExport, pivotsExport, timelinesExport, slicersExport, extraDrawingPaths)));
    await writer.add('_rels/.rels', new TextReader('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<Relationships xmlns="${packageRelationshipNamespace}">` +
      `<Relationship Id="rId1" Type="${relationshipNamespace}/officeDocument" Target="xl/workbook.xml"/>` +
      '</Relationships>'));
    await writer.add('xl/workbook.xml', new TextReader(workbookXml(
      document,
      wbRels.pivotCacheRels,
      wbRels.slicerCacheRIds,
      wbRels.timelineCacheRIds,
      [
        ...timelinesExport.allTimelines.map(t => t.cacheName),
        ...slicersExport.caches.map(c => c.cacheName),
      ],
    )));
    await writer.add('xl/_rels/workbook.xml.rels', new TextReader(wbRels.xml));
    await writer.add('xl/styles.xml', new TextReader(styles.toXml()));
    await writer.add('xl/theme/theme1.xml', new TextReader(writeWorkbookThemeXml(document.theme, document.defaultShapeStyle)));
    if (hasSharedStrings) await writer.add('xl/sharedStrings.xml', new TextReader(strings.xml));
    if (exportState.hasDynamicArrays) await writer.add('xl/metadata.xml', new TextReader(writeDynamicArrayMetadataXml()));
    for (const tablePart of tablesExport.allTables) {
      await writer.add(tablePart.path, new TextReader(tablePart.xml));
    }
    for (const pivotPart of pivotsExport.allPivots) {
      await writer.add(pivotPart.pivotPath, new TextReader(pivotPart.pivotXml));
      await writer.add(pivotPart.pivotRelsPath, new TextReader(pivotPart.pivotRelsXml));
      await writer.add(pivotPart.cacheDefPath, new TextReader(pivotPart.cacheDefXml));
      await writer.add(pivotPart.cacheDefRelsPath, new TextReader(pivotPart.cacheDefRelsXml));
      await writer.add(pivotPart.cacheRecordsPath, new TextReader(pivotPart.cacheRecordsXml));
    }
    for (const tlPart of timelinesExport.allTimelines) {
      await writer.add(tlPart.timelinePath, new TextReader(tlPart.xml));
      await writer.add(tlPart.cachePath, new TextReader(tlPart.cacheXml));
    }
    for (const sp of slicersExport.sheetParts) {
      await writer.add(sp.slicerPath, new TextReader(sp.slicerXml));
    }
    for (const sc of slicersExport.caches) {
      await writer.add(sc.cachePath, new TextReader(sc.cacheXml));
    }
    for (const chartPart of drawingsExport.chartParts) {
      await writer.add(chartPart.path, new TextReader(chartPart.xml));
      if (chartPart.isChartEx) {
        const match = /([^/]+)\.xml$/i.exec(chartPart.path);
        const fileName = match?.[1] ?? 'chartEx1';
        const num = /(\d+)$/.exec(fileName)?.[1] ?? '1';
        await writer.add(`xl/charts/style${num}.xml`, new TextReader(buildChartStyleXml()));
        await writer.add(`xl/charts/colors${num}.xml`, new TextReader(buildChartColorStyleXml()));
        const chartExRels =
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
          `<Relationship Id="rId1" Type="${chartStyleRelType}" Target="style${num}.xml"/>` +
          `<Relationship Id="rId2" Type="${chartColorStyleRelType}" Target="colors${num}.xml"/>` +
          `</Relationships>`;
        await writer.add(`xl/charts/_rels/${fileName}.xml.rels`, new TextReader(chartExRels));
      }
    }
    for (const mediaPart of drawingsExport.mediaParts) {
      await writer.add(mediaPart.path, new Uint8ArrayReader(mediaPart.bytes));
    }
    for (const inkPart of drawingsExport.inkParts) {
      await writer.add(inkPart.path, new TextReader(inkPart.xml));
    }
    for (const drawingPart of drawingsExport.sheetDrawings) {
      await writer.add(drawingPart.drawingPath, new TextReader(drawingPart.xml));
      if (drawingPart.relsPath && drawingPart.relsXml) {
        await writer.add(drawingPart.relsPath, new TextReader(drawingPart.relsXml));
      }
    }
    for (const [index, ref] of sheetRefs.entries()) {
      const sheetDrawing = drawingBySheetIndex.get(index);
      if (ref.isChart) {
        await writer.add(ref.partPath, new TextReader(chartsheetXml(ref.sheet, Boolean(sheetDrawing))));
        if (sheetDrawing) {
          await writer.add(
            ref.relsPath,
            new TextReader(
              '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
              `<Relationships xmlns="${packageRelationshipNamespace}">` +
              `<Relationship Id="rId1" Type="${drawingRelType}" Target="../drawings/drawing${sheetDrawing.drawingNumber}.xml"/>` +
              '</Relationships>',
            ),
          );
        }
        continue;
      }
      const sheetEntry = sheets[index]!;
      const sheetNum = ref.partNum;
      await writer.add(ref.partPath, new TextReader(sheetEntry.xml));
      const sheetComments = ref.sheet.comments;
      const relEntries: string[] = [];
      if (sheetComments?.length) {
        await writer.add(`xl/comments${sheetNum}.xml`, new TextReader(buildCommentsXml(sheetComments)));
        await writer.add(`xl/drawings/vmlDrawing${sheetNum}.vml`, new TextReader(buildCommentsVmlXml(sheetComments, ref.sheet)));
        relEntries.push(
          `<Relationship Id="rId1" Type="${vmlDrawingRelType}" Target="../drawings/vmlDrawing${sheetNum}.vml"/>`,
          `<Relationship Id="rId2" Type="${commentsRelType}" Target="../comments${sheetNum}.xml"/>`,
        );
      }
      if (sheetDrawing && sheetEntry.drawingRId) {
        relEntries.push(
          `<Relationship Id="${sheetEntry.drawingRId}" Type="${drawingRelType}" Target="../drawings/drawing${sheetDrawing.drawingNumber}.xml"/>`,
        );
      }
      for (const rel of sheetEntry.hyperlinkRels) {
        relEntries.push(
          `<Relationship Id="${rel.id}" Type="${hyperlinkRelType}" Target="${escapeAttribute(rel.target)}" TargetMode="External"/>`,
        );
      }
      for (const rel of sheetEntry.tableRels) {
        relEntries.push(
          `<Relationship Id="${rel.id}" Type="${tableRelType}" Target="${escapeAttribute(rel.target)}"/>`,
        );
      }
      for (const rel of sheetEntry.pivotRels) {
        relEntries.push(
          `<Relationship Id="${rel.id}" Type="${pivotTableRelType}" Target="${escapeAttribute(rel.target)}"/>`,
        );
      }
      for (const rel of sheetEntry.timelineRels) {
        relEntries.push(
          `<Relationship Id="${rel.id}" Type="${timelineRelType}" Target="${escapeAttribute(rel.target)}"/>`,
        );
      }
      if (sheetEntry.slicerRel) {
        relEntries.push(
          `<Relationship Id="${sheetEntry.slicerRel.id}" Type="${slicerRelType}" Target="${escapeAttribute(sheetEntry.slicerRel.target)}"/>`,
        );
      }
      if (relEntries.length > 0) {
        await writer.add(
          ref.relsPath,
          new TextReader(
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            `<Relationships xmlns="${packageRelationshipNamespace}">` +
            relEntries.join('') +
            '</Relationships>',
          ),
        );
      }
    }
  } catch (error) {
    await writer.close().catch(() => {});
    if (error instanceof PackageException) throw error;
    throw error;
  }
  const blob = await writer.close();
  return { blob, report };
}
