import type { Element } from '@xmldom/xmldom';
import { BlobReader, ZipReader } from '@zip.js/zip.js';
import { parseFormula, copyReferences, UnsupportedFormulaReference } from '../../core/formula-references';
import { normalizeOoxmlPivotStyle } from '../../core/pivot-style';
import { normalizeOoxmlTableStyle, type CustomTableStyle } from '../../core/table-style';
import { isValidSlicerStyle, nextSlicerName, type SlicerDocument, type SlicerStyleId } from '../../core/slicer';
import { type TimelineDocument } from '../../core/timeline';
import {
  normalizeOoxmlTimelineDate,
  parseTimelineFromElements,
  type ParsedTimelineCacheInfo,
} from './xlsx-timelines';
import {
  defaultPivotValueLabel,
  nextPivotName,
  type PivotAggregation,
  type PivotAxisField,
  type PivotFieldGroup,
  type PivotFilterField,
  type PivotGroupBy,
  type PivotReportLayout,
  type PivotConsolidationRangeSet,
  type PivotShowValuesAs,
  type PivotSource,
  type PivotStyleId,
  type PivotSubtotalPosition,
  type PivotTableDocument,
  type PivotValueField,
} from '../../core/pivot';
import type {
  CellCache, CellDocument, CellExtent, CellStyle, DocumentId, IdFactory, SheetDocument, SheetFilter,
  SpillDimensions, TableDesign, WorkbookDocument, WorkbookName,
} from '../../core/workbook';
import { parseCellReferenceOrRange, splitLocationSheetAndRef } from '../../core/hyperlink';
import { normalizeCellTextRuns, richTextLimits, type CellTextRun } from '../../core/rich-text';
import { cellKey, documentLimits, DocumentError, emptyChartSheet, formulaErrors, type SheetKind } from '../../core/workbook';
import { isValidWorkbookIdentifier, newTableDesign, normalizeAnchorArrayFormula } from '../../core/workbook-names';
import { ordinalNameKey, overlaps, validateExtent, validateWorkbook } from '../../core/workbook-validation';
import { materializePivotDocument } from '../../application/pivot-commands';
import { supportedFunctions } from '../../calculation/formula-functions';
import { evaluatePivotTable } from '../../calculation/pivot-engine';
import { desktopZipBudget } from '../bounded-zip';
import { PackageException } from '../native';
import { commentsRelType, readSheetComments, vmlDrawingRelType } from './xlsx-comments';
import { readAutoFilterElement, readSheetAutoFilter, readWorksheetSortState } from './xlsx-autofilter';
import { readSheetConditionalFormats } from './xlsx-conditional-formats';
import { readSheetDataValidations } from './xlsx-data-validations';
import { hyperlinkRelType, readSheetHyperlinks } from './xlsx-hyperlinks';
import { readDynamicArrayMetadata, sheetMetadataRelType } from './xlsx-metadata';
import {
  parsePrintAreaDefinedName,
  parsePrintTitlesDefinedName,
  readSheetPageSetup,
  type SheetDefinedPrint,
} from './xlsx-page-setup';
import { readProtectedRanges, readSheetProtection, readWorkbookProtection } from './xlsx-protection';
import { readSheetScenarios } from './xlsx-scenarios';
import { readSheetSparklines } from './xlsx-sparklines';
import { readOoxmlRichText, readStyles, type OoxmlRichText } from './xlsx-styles';
import { readThemeColors, resolveOoxmlColor } from './xlsx-colors';
import { readDefaultShapeStyle, readWorkbookTheme } from './xlsx-theme';
import {
  attr, childElements, firstChild, isTruthyAttribute, parseInvariantNumber, parseXmlPart,
  relationshipNamespace, textOf,
} from './xlsx-xml';
import { exchangeCodes, XlsxReport } from './xlsx-report';
import { importCharts } from './xlsx-charts';
import { importDrawings } from './xlsx-drawings';
import { applyLegacyImplicitIntersection, normalizeStructuredReferencesForImport, stripXlfnPrefixes } from './xlsx-formulas';
import { dataTableSource, parseInputCell } from '../../core/what-if';
import { columnIndex } from '../../core/formula-references';

const cfbSignature = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const worksheetPart = /^xl\/worksheets\/[^/]+\.xml$/iu;
const chartsheetPart = /^xl\/chartsheets\/[^/]+\.xml$/iu;
const chartsheetRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet';
const worksheetRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const tablePart = /^xl\/tables\/[^/]+\.xml$/iu;
const pivotTablePart = /^(?:xl\/)?pivottables\/[^/]+\.xml$/iu;
const pivotRelsPart = /^(?:xl\/)?pivottables\/_rels\/[^/]+\.rels$/iu;
const pivotCacheDefPart = /^(?:xl\/)?pivotcache\/pivotcachedefinition[^/]*\.xml$/iu;
const drawingPart = /^xl\/drawings\/[^/]+\.xml$/iu;
const vmlDrawingPart = /^xl\/drawings\/[^/]+\.vml$/iu;
const commentsPart = /^xl\/comments(?:\/[^/]+|[^/]*)\.xml$/iu;
const drawingRelsPart = /^xl\/drawings\/_rels\/[^/]+\.rels$/iu;
const inkPart = /^xl\/ink\/[^/]+\.xml$/iu;
const chartPart = /^xl\/charts\/chart[^/]*\.xml$/iu;
const metadataPart = /^xl\/metadata[^/]*\.xml$/iu;
const themePart = /^xl\/theme\/[^/]+\.xml$/iu;
const themeRelsPart = /^xl\/theme\/_rels\/[^/]+\.rels$/iu;
const slicerPart = /^xl\/slicers\/[^/]+\.xml$/iu;
const slicerCachePart = /^xl\/slicercaches\/[^/]+\.xml$/iu;
const timelinePart = /^xl\/timelines\/[^/]+\.xml$/iu;
const timelineCachePart = /^xl\/timelinecaches\/[^/]+\.xml$/iu;
const themeRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';
const maxReportedNames = 12;

export interface XlsxImport {
  readonly document: WorkbookDocument;
  readonly report: XlsxReport;
}

interface PackageContent {
  readonly parts: ReadonlyMap<string, Uint8Array>;
  readonly entries: readonly string[];
}

function isWantedPart(name: string): boolean {
  const lower = name.toLowerCase();
  return lower === '[content_types].xml' || lower === 'xl/workbook.xml' ||
    lower === 'xl/_rels/workbook.xml.rels' || lower === 'xl/sharedstrings.xml' ||
    lower === 'xl/styles.xml' || themePart.test(name) || themeRelsPart.test(name) || metadataPart.test(name) || worksheetPart.test(name) ||
    chartsheetPart.test(name) ||
    tablePart.test(name) || pivotTablePart.test(name) || pivotRelsPart.test(name) || pivotCacheDefPart.test(name) ||
    slicerPart.test(name) || slicerCachePart.test(name) ||
    timelinePart.test(name) || timelineCachePart.test(name) ||
    drawingPart.test(name) || vmlDrawingPart.test(name) || commentsPart.test(name) || drawingRelsPart.test(name) || inkPart.test(name) || chartPart.test(name) ||
    lower.startsWith('xl/media/') ||
    lower.endsWith('.rels') && (lower.startsWith('xl/worksheets/_rels/') || lower.startsWith('xl/chartsheets/_rels/'));
}

/** Bounded sequential package read. Only the OOXML parts this adapter maps are retained. */
async function readPackage(blob: Blob): Promise<PackageContent> {
  if (blob.size > desktopZipBudget.compressedBytes) {
    throw new PackageException(`XLSX exceeds the ${desktopZipBudget.compressedBytes} byte limit. No document was adopted.`);
  }
  const head = new Uint8Array(await blob.slice(0, 8).arrayBuffer());
  if (cfbSignature.every((byte, index) => head[index] === byte)) {
    throw new PackageException('Encrypted/password-protected or legacy Excel files are unsupported. Save an unencrypted .xlsx file first.');
  }
  const reader = new ZipReader(new BlobReader(blob), {
    strictness: 'strict', checkCrc32: true, checkOverlappingEntry: true, useWebWorkers: false,
  });
  const parts = new Map<string, Uint8Array>();
  const entries: string[] = [];
  const seen = new Set<string>();
  let expanded = 0;
  try {
    for await (const entry of reader.getEntriesGenerator()) {
      if (entries.length >= desktopZipBudget.entries) {
        throw new PackageException('XLSX has more than ' + desktopZipBudget.entries + ' entries. No document was adopted.');
      }
      if (entry.directory) continue;
      const name = entry.filename.replaceAll('\\', '/');
      if (name.includes('..') || name.startsWith('/') || name.includes(':') ||
        name.split('/').some(segment => !segment || segment === '.')) {
        throw new PackageException(`XLSX entry path is not allowed: ${entry.filename}`);
      }
      const key = name.toLowerCase();
      if (seen.has(key)) throw new PackageException('Duplicate XLSX package entry. No document was adopted.');
      seen.add(key);
      if (entry.encrypted) throw new PackageException('Encrypted XLSX packages are unsupported. No document was adopted.');
      entries.push(name);
      if (entry.uncompressedSize > desktopZipBudget.entryBytes) {
        throw new PackageException('XLSX exceeds expanded package limits. No document was adopted.');
      }
      expanded += entry.uncompressedSize;
      if (expanded > desktopZipBudget.expandedBytes) {
        throw new PackageException('XLSX exceeds expanded package limits. No document was adopted.');
      }
      if (!isWantedPart(name)) continue;
      const chunks: Uint8Array[] = [];
      let size = 0;
      await entry.getData(new WritableStream<Uint8Array>({
        write(chunk) {
          size += chunk.byteLength;
          if (size > desktopZipBudget.entryBytes) {
            throw new PackageException('XLSX exceeds expanded package limits. No document was adopted.');
          }
          chunks.push(chunk);
        },
      }));
      const bytes = new Uint8Array(size);
      let offset = 0;
      for (const chunk of chunks) { bytes.set(chunk, offset); offset += chunk.byteLength; }
      parts.set(name.toLowerCase(), bytes);
    }
  } catch (error) {
    if (error instanceof PackageException) throw error;
    throw new PackageException('XLSX could not be read as a ZIP package. No document was adopted.');
  } finally {
    await reader.close().catch(() => {});
  }
  return { parts, entries };
}

function scanEntries(entries: readonly string[], report: XlsxReport): void {
  for (const name of entries) {
    const lower = name.toLowerCase();
    if (lower === 'xl/vbaproject.bin') {
      throw new PackageException('Macro-enabled Excel files are unsupported, including renamed .xlsm files.');
    }
    if (lower.startsWith('xl/threadedcomments')) {
      report.add(exchangeCodes.comments, 'Threaded comments were not imported.');
    } else if (lower.startsWith('xl/externallinks/')) {
      report.add(exchangeCodes.externalLinks, 'External links were not imported.');
    } else if (lower.startsWith('xl/diagrams/') || lower.startsWith('xl/activex/') || lower.startsWith('xl/ctrlprops/')) {
      report.add(exchangeCodes.drawings,
        'Unsupported drawing constructs (SmartArt, ActiveX, 3D/WordArt effects, or unsupported media formats) were omitted.');
    }
  }
}

function checkContentType(parts: ReadonlyMap<string, Uint8Array>): void {
  const bytes = parts.get('[content_types].xml');
  if (!bytes) return;
  const { root } = parseXmlPart(bytes, 'The XLSX content-types part');
  for (const element of childElements(root, 'Override')) {
    const partName = attr(element, 'PartName')?.toLowerCase();
    const contentType = attr(element, 'ContentType') ?? '';
    if (partName === '/xl/workbook.xml' &&
      /macroenabled|binary/i.test(contentType)) {
      throw new PackageException('Macro-enabled or binary Excel workbooks are unsupported. Save an unencrypted .xlsx file first.');
    }
  }
}

function relationshipId(element: Element): string | undefined {
  const qualified = element.getAttributeNS(relationshipNamespace, 'id');
  return qualified === null || qualified === '' ? attr(element, 'r:id') : qualified;
}

function resolveTarget(target: string): string {
  const resolved = resolveRelativeTarget('xl/workbook.xml', target);
  if (!resolved) throw new PackageException('XLSX sheet target is not allowed.');
  return resolved;
}

function relsPathFor(partPath: string): string {
  const slash = partPath.lastIndexOf('/');
  const dir = slash >= 0 ? partPath.slice(0, slash) : '';
  const file = slash >= 0 ? partPath.slice(slash + 1) : partPath;
  return `${dir ? `${dir}/` : ''}_rels/${file}.rels`;
}

function resolveRelativeTarget(basePartPath: string, target: string): string | undefined {
  const text = target.replaceAll('\\', '/').trim();
  if (!text || text.includes(':')) return undefined;
  const segments = text.startsWith('/')
    ? []
    : basePartPath.split('/').slice(0, -1);
  for (const part of text.replace(/^\/+/u, '').split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') {
      if (segments.length === 0) return undefined;
      segments.pop();
      continue;
    }
    segments.push(part);
  }
  return segments.join('/');
}

interface OoxmlRel {
  readonly id: string;
  readonly type: string;
  readonly target: string;
}

function readRelationships(parts: ReadonlyMap<string, Uint8Array>, partPath: string): readonly OoxmlRel[] {
  const bytes = parts.get(relsPathFor(partPath).toLowerCase());
  if (!bytes) return [];
  const doc = parseXmlPart(bytes, `Relationships for ${partPath}`);
  const rels: OoxmlRel[] = [];
  for (const rel of childElements(doc.root, 'Relationship')) {
    if (attr(rel, 'TargetMode') === 'External') continue;
    const id = attr(rel, 'Id');
    const type = attr(rel, 'Type') ?? '';
    const rawTarget = attr(rel, 'Target');
    if (!id || !rawTarget) continue;
    const target = resolveRelativeTarget(partPath, rawTarget);
    if (target) rels.push({ id, type, target });
  }
  return rels;
}

function readExternalHyperlinkRelationships(
  parts: ReadonlyMap<string, Uint8Array>,
  partPath: string,
): ReadonlyMap<string, string> {
  const bytes = parts.get(relsPathFor(partPath).toLowerCase());
  const externalRels = new Map<string, string>();
  if (!bytes) return externalRels;
  const doc = parseXmlPart(bytes, `Relationships for ${partPath}`);
  for (const rel of childElements(doc.root, 'Relationship')) {
    const id = attr(rel, 'Id');
    const type = attr(rel, 'Type') ?? '';
    const rawTarget = attr(rel, 'Target');
    const targetMode = attr(rel, 'TargetMode');
    if (!id || !rawTarget) continue;
    if (type.toLowerCase() === hyperlinkRelType.toLowerCase() && targetMode === 'External') {
      externalRels.set(id, rawTarget);
    }
  }
  return externalRels;
}

function workspaceSerial(iso: string): number {
  const parsed = Date.parse(iso);
  if (!Number.isFinite(parsed)) throw new PackageException('XLSX contains an invalid date value. No document was adopted.');
  return parsed / 86_400_000 + 25_569;
}

function errorValue(text: string): typeof formulaErrors[number] {
  const key = text.trim().toUpperCase();
  if (!(formulaErrors as readonly string[]).includes(key)) {
    throw new PackageException(`Unsupported error ${text}. No document was adopted.`);
  }
  return key as typeof formulaErrors[number];
}

type ImportedFormulaStatus = 'supported' | 'unsupported' | 'malformed';

function hasUnsupportedExcelSyntax(source: string): boolean {
  const unquoted = source.replace(/"(?:""|[^"])*"|'(?:''|[^'])*'/gu, ' ');
  return /(?:\.:|:\.)/u.test(unquoted);
}

function classifyImportedFormula(
  source: string,
  tables: readonly WorkbookName[],
  sheetId: DocumentId,
  row: number,
  column: number,
): ImportedFormulaStatus {
  let expression;
  try {
    expression = parseFormula(source).expression;
  } catch (exception) {
    return exception instanceof UnsupportedFormulaReference || hasUnsupportedExcelSyntax(source)
      ? 'unsupported'
      : 'malformed';
  }
  function structuredSupported(reference: Extract<ReturnType<typeof parseFormula>['expression'], { kind: 'structured' }>['reference']): boolean {
    if (reference.table) {
      const targetKey = ordinalNameKey(reference.table);
      return tables.some(entry => entry.isTable && ordinalNameKey(entry.name) === targetKey);
    }
    return tables.some(entry =>
      entry.isTable &&
      entry.area.sheetId === sheetId &&
      row >= entry.area.row && row < entry.area.row + entry.area.rows &&
      column >= entry.area.column && column < entry.area.column + entry.area.columns,
    );
  }
  function nameSupported(nameText: string): boolean {
    const targetKey = ordinalNameKey(nameText);
    return tables.some(entry =>
      !entry.isTable &&
      (entry.formula !== undefined || !entry.area.invalid) &&
      (entry.scopeSheetId === undefined || entry.scopeSheetId === sheetId) &&
      ordinalNameKey(entry.name) === targetKey,
    );
  }
  function visit(node: ReturnType<typeof parseFormula>['expression']): boolean {
    switch (node.kind) {
      case 'call': return (!supportedFunctions.has(node.name) && !nameSupported(node.name)) || node.args.some(visit);
      case 'reference': return node.reference.endSheet !== undefined;
      case 'name':
        return !nameSupported(node.name);
      case 'structured':
        return !structuredSupported(node.reference);
      case 'spill':
      case 'unary':
        return visit(node.kind === 'spill' ? node.target : node.value);
      case 'invoke':
        return visit(node.callee) || node.args.some(visit);
      case 'union': return node.parts.some(visit);
      case 'binary': return node.operator === ' ' || visit(node.left) || visit(node.right);
      default:
        return false;
    }
  }
  return visit(expression) ? 'unsupported' : 'supported';
}

function sharedFormulaText(master: string, dr: number, dc: number): string | undefined {
  if (dr === 0 && dc === 0) return master;
  try {
    return copyReferences('=' + master, dr, dc).slice(1);
  } catch {
    return undefined;
  }
}

interface RawCell {
  readonly row: number;
  readonly column: number;
  readonly address: string;
  readonly type?: string;
  readonly styleIndex?: number;
  readonly cm?: number;
  readonly value?: string;
  readonly inline?: string;
  readonly inlineRuns?: readonly CellTextRun[];
  readonly formula?: {
    readonly text?: string;
    readonly kind?: string;
    readonly si?: string;
    readonly ref?: string;
    readonly dt2D?: boolean;
    readonly dtr?: boolean;
    readonly r1?: string;
    readonly r2?: string;
    readonly del1?: boolean;
    readonly del2?: boolean;
  };
}

function parseArea(reference: string): CellExtent | undefined {
  const parts = reference.split(':');
  if (parts.length > 2) return undefined;
  const endpoint = (text: string) => {
    const match = /^([A-Z]{1,3})([1-9][0-9]*)$/u.exec(text.trim().replaceAll('$', '').toUpperCase());
    if (!match?.[1] || !match[2]) return undefined;
    const column = [...match[1]].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
    return { row: Number(match[2]), column };
  };
  const first = endpoint(parts[0]!);
  const last = endpoint(parts[1] ?? parts[0]!);
  if (!first || !last) return undefined;
  return {
    row: Math.min(first.row, last.row), column: Math.min(first.column, last.column),
    rows: Math.abs(last.row - first.row) + 1, columns: Math.abs(last.column - first.column) + 1,
  };
}

function readSharedStrings(
  bytes: Uint8Array | undefined,
  report: XlsxReport,
  themeColors: readonly string[],
  indexedPalette: readonly string[] | undefined,
): OoxmlRichText[] {
  if (!bytes) return [];
  const { root } = parseXmlPart(bytes, 'The XLSX shared strings part');
  return childElements(root, 'si').map(item => readOoxmlRichText(item, report, themeColors, indexedPalette));
}

function sharedEntry(raw: string, shared: readonly OoxmlRichText[]): OoxmlRichText {
  const trimmed = raw.trim();
  const index = trimmed.length > 0 ? Number(trimmed) : Number.NaN;
  if (!Number.isInteger(index) || index < 0 || index >= shared.length) {
    throw new PackageException('XLSX contains an invalid shared-string reference. No document was adopted.');
  }
  return shared[index]!;
}

function applyImportedRichText(
  value: string,
  runs: readonly CellTextRun[] | undefined,
  style: CellStyle | undefined,
  report: XlsxReport,
): CellTextRun[] | undefined {
  if (!runs?.length) return undefined;
  const base: CellStyle = { fontFamily: 'Calibri', fontSize: 11, ...(style ?? {}) };
  let normalized = normalizeCellTextRuns(runs, base);
  if (!normalized || normalized.map(run => run.text).join('') !== value) return undefined;
  if (normalized.length > richTextLimits.maxRunsPerCell) {
    report.add(exchangeCodes.richText, 'Rich-text runs beyond 256 were merged into the last retained run.');
    const kept = normalized.slice(0, richTextLimits.maxRunsPerCell);
    const extra = normalized.slice(richTextLimits.maxRunsPerCell).map(run => run.text).join('');
    const last = kept[kept.length - 1]!;
    kept[kept.length - 1] = { text: last.text + extra, ...(last.style ? { style: last.style } : {}) };
    normalized = kept;
  }
  return normalized;
}

function readMerges(raw: Element): CellExtent[] {
  const merges: CellExtent[] = [];
  for (const merge of childElements(firstChild(raw, 'mergeCells'), 'mergeCell')) {
    const reference = attr(merge, 'ref');
    const area = reference ? parseArea(reference) : undefined;
    if (!area || area.rows * area.columns < 2 || area.row + area.rows - 1 > documentLimits.rows ||
      area.column + area.columns - 1 > documentLimits.columns) {
      throw new PackageException('XLSX contains a merged range outside supported workbook bounds. No document was adopted.');
    }
    merges.push(area);
  }
  return merges;
}

function readCellCacheValue(
  record: RawCell,
  shared: readonly OoxmlRichText[],
  use1904: boolean,
  dateFormatted: boolean,
  report: XlsxReport,
  allowDateType = false,
): CellCache | undefined {
  const numeric = record.type === undefined || record.type === 'n' ? record.value : undefined;
  if (numeric !== undefined && numeric.trim().length > 0) {
    const value = parseInvariantNumber(numeric, 'XLSX contains an invalid numeric value/cache.');
    return { kind: 'number', value };
  }
  if (record.type === 'b' && record.value !== undefined && record.value.trim().length > 0) {
    return { kind: 'boolean', value: record.value === '1' || record.value === 'true' };
  }
  if (record.type === 'str' && record.value !== undefined) {
    return { kind: 'text', value: record.value };
  }
  if (record.type === 's' && record.value !== undefined && record.value.trim().length > 0) {
    const entry = sharedEntry(record.value, shared);
    if (entry.runs?.length) {
      report.add(exchangeCodes.richText, 'Rich-text formatting on formula caches was omitted.');
    }
    return { kind: 'text', value: entry.text };
  }
  if (record.type === 'inlineStr' && record.inline !== undefined) {
    if (record.inlineRuns?.length) {
      report.add(exchangeCodes.richText, 'Rich-text formatting on formula caches was omitted.');
    }
    return { kind: 'text', value: record.inline };
  }
  if (allowDateType && record.type === 'd' && record.value !== undefined && record.value.trim().length > 0) {
    return { kind: 'number', value: workspaceSerial(record.value) };
  }
  if (record.type === 'e' && record.value !== undefined && record.value.trim().length > 0) {
    return { kind: 'error', value: errorValue(record.value) };
  }
  return undefined;
}

function readWorksheet(raw: Element, sheetId: DocumentId, sheetName: string, merges: readonly CellExtent[],
  tables: readonly WorkbookName[], sheetFilter: SheetFilter | undefined,
  dynamicArrayCm: ReadonlySet<number>,
  shared: readonly OoxmlRichText[], styles: ReturnType<typeof readStyles>,
  themeColors: readonly string[],
  use1904: boolean, report: XlsxReport, makeId: IdFactory, counters: { cells: number; formulas: number },
  externalRels: ReadonlyMap<string, string>,
  definedPrint?: SheetDefinedPrint): SheetDocument {
  const sheetData = firstChild(raw, 'sheetData');
  const rows = sheetData ? childElements(sheetData, 'row') : [];
  const rawCells: RawCell[] = [];
  const masters = new Map<string, RawCell>();
  let previousRow = 0;

  for (const row of rows) {
    const rawRow = attr(row, 'r');
    const rowIndex = rawRow === undefined ? previousRow + 1 : Number(rawRow);
    previousRow = rowIndex;
    if (!Number.isInteger(rowIndex) || rowIndex < 1 || rowIndex > documentLimits.rows) {
      throw new PackageException('Row dimensions are outside supported workbook limits. No document was adopted.');
    }
    for (const cell of childElements(row, 'c')) {
      const address = attr(cell, 'r');
      if (!address) throw new PackageException('XLSX cell address is missing. No document was adopted.');
      const parsed = parseArea(address);
      if (!parsed || parsed.rows !== 1 || parsed.columns !== 1) {
        throw new PackageException('XLSX cell is outside supported workbook limits. No document was adopted.');
      }
      if (parsed.row > documentLimits.rows || parsed.column > documentLimits.columns) {
        throw new PackageException('XLSX cell is outside supported workbook limits. No document was adopted.');
      }
      if (++counters.cells > documentLimits.cells) {
        throw new PackageException('XLSX exceeds supported cell count. No document was adopted.');
      }
      const formula = firstChild(cell, 'f');
      let formulaRecord: RawCell['formula'];
      if (formula) {
        if (++counters.formulas > documentLimits.formulas) {
          throw new PackageException('XLSX exceeds supported formula count. No document was adopted.');
        }
        formulaRecord = {
          ...(textOf(formula) ? { text: textOf(formula)! } : {}),
          ...(attr(formula, 't') ? { kind: attr(formula, 't')! } : {}),
          ...(attr(formula, 'si') ? { si: attr(formula, 'si')! } : {}),
          ...(attr(formula, 'ref') ? { ref: attr(formula, 'ref')! } : {}),
          ...(isTruthyAttribute(formula, 'dt2D') ? { dt2D: true } : {}),
          ...(isTruthyAttribute(formula, 'dtr') ? { dtr: true } : {}),
          ...(attr(formula, 'r1') ? { r1: attr(formula, 'r1')! } : {}),
          ...(attr(formula, 'r2') ? { r2: attr(formula, 'r2')! } : {}),
          ...(isTruthyAttribute(formula, 'del1') ? { del1: true } : {}),
          ...(isTruthyAttribute(formula, 'del2') ? { del2: true } : {}),
        };
      }
      const styleIndex = attr(cell, 's') === undefined ? undefined : Number(attr(cell, 's'));
      if (styleIndex !== undefined && (!Number.isInteger(styleIndex) || styleIndex < 0)) {
        throw new PackageException('XLSX style index is invalid. No document was adopted.');
      }
      const rawCm = attr(cell, 'cm');
      const cm = rawCm !== undefined && /^[1-9][0-9]*$/u.test(rawCm) ? Number(rawCm) : undefined;
      const inlineEl = attr(cell, 't') === 'inlineStr' ? firstChild(cell, 'is') : undefined;
      const inlineRich = inlineEl
        ? readOoxmlRichText(inlineEl, report, themeColors, styles.indexedPalette)
        : undefined;
      const record: RawCell = {
        row: parsed.row, column: parsed.column, address,
        ...(attr(cell, 't') ? { type: attr(cell, 't')! } : {}),
        ...(styleIndex !== undefined ? { styleIndex } : {}),
        ...(cm !== undefined ? { cm } : {}),
        ...(textOf(firstChild(cell, 'v')) !== undefined ? { value: textOf(firstChild(cell, 'v'))! } : {}),
        ...(inlineRich ? { inline: inlineRich.text, ...(inlineRich.runs ? { inlineRuns: inlineRich.runs } : {}) } : {}),
        ...(formulaRecord ? { formula: formulaRecord } : {}),
      };
      if (formulaRecord?.kind === 'shared' && formulaRecord.si && formulaRecord.text) {
        masters.set(formulaRecord.si, record);
      }
      rawCells.push(record);
    }
  }

  let usedMaxRow = 1;
  let usedMaxColumn = 1;
  for (const record of rawCells) {
    if (record.row > usedMaxRow) usedMaxRow = record.row;
    if (record.column > usedMaxColumn) usedMaxColumn = record.column;
  }
  const dimensions = readDimensions(raw, usedMaxRow, usedMaxColumn, styles, report);
  const styledRows = new Set(dimensions.rows.filter(r => r.style !== undefined).map(r => r.index));
  const styledColumns = new Set(dimensions.columns.filter(c => c.style !== undefined).map(c => c.index));

  const rawByCoord = new Map<number, RawCell>();
  for (const record of rawCells) {
    rawByCoord.set(cellKey(record), record);
  }
  const anchorSpills = new Map<number, { readonly id: DocumentId; readonly extent: SpillDimensions }>();
  const cseArrayAnchors = new Map<number, { readonly id: DocumentId; readonly extent: SpillDimensions }>();
  const dataTableAnchors = new Map<number, { readonly id: DocumentId; readonly extent: SpillDimensions; readonly source: string }>();
  const invalidDataTableCoords = new Set<number>();
  const spillOwnerByCoord = new Map<number, { readonly ownerId: DocumentId; readonly row: number; readonly column: number }>();
  for (const record of rawCells) {
    if (record.formula?.kind !== 'array') continue;
    const isDynamicArray = record.cm !== undefined && dynamicArrayCm.has(record.cm);
    if (!record.formula.text) {
      if (!isDynamicArray) {
        report.add(exchangeCodes.arrayFormula, `${sheetName}!${record.address} is an array formula. Its text is kept and it is not evaluated.`);
      }
      continue;
    }
    const normalized = stripXlfnPrefixes(record.formula.text.startsWith('=') ? record.formula.text.slice(1) : record.formula.text);
    const source = normalizeStructuredReferencesForImport('=' + normalized, tables, sheetId, record.row, record.column);
    if (source.length > documentLimits.formulaLength) {
      if (!isDynamicArray) {
        report.add(exchangeCodes.arrayFormula, `${sheetName}!${record.address} is an array formula. Its text is kept and it is not evaluated.`);
      }
      continue;
    }
    const isExternal = classifyImportedFormula(source, tables, sheetId, record.row, record.column) !== 'supported';
    if (isDynamicArray && isExternal) continue;
    const area = record.formula.ref
      ? parseArea(record.formula.ref)
      : (!isDynamicArray ? { row: record.row, column: record.column, rows: 1, columns: 1 } : undefined);
    const validArea = area !== undefined &&
      area.row === record.row &&
      area.column === record.column &&
      area.rows >= 1 && area.columns >= 1 &&
      area.rows * area.columns <= 100_000 &&
      area.row + area.rows - 1 <= documentLimits.rows &&
      area.column + area.columns - 1 <= documentLimits.columns;
    if (!validArea) {
      if (!isDynamicArray) {
        report.add(exchangeCodes.arrayFormula, `${sheetName}!${record.address} is an array formula. Its text is kept and it is not evaluated.`);
      }
      continue;
    }
    if (!isDynamicArray && area.rows * area.columns === 1) {
      const anchorKey = cellKey(record);
      if (spillOwnerByCoord.has(anchorKey) || anchorSpills.has(anchorKey) || cseArrayAnchors.has(anchorKey)) {
        report.add(exchangeCodes.arrayFormula, `${sheetName}!${record.address} is an array formula. Its text is kept and it is not evaluated.`);
        continue;
      }
      cseArrayAnchors.set(anchorKey, { id: makeId(), extent: { rows: 1, columns: 1 } });
      continue;
    }
    if (area.rows * area.columns <= 1) continue;
    const conflictsWithStructure =
      merges.some(merge => overlaps(merge, area)) ||
      tables.some(table => table.isTable && !table.area.invalid && table.area.sheetId === sheetId && overlaps(table.area, area));
    let canClaim = !conflictsWithStructure;
    for (let r = area.row; r < area.row + area.rows && canClaim; r++) {
      for (let c = area.column; c < area.column + area.columns; c++) {
        const key = cellKey({ row: r, column: c });
        if (r === record.row && c === record.column) {
          if (spillOwnerByCoord.has(key) || anchorSpills.has(key) || cseArrayAnchors.has(key)) { canClaim = false; break; }
          continue;
        }
        if (spillOwnerByCoord.has(key) || anchorSpills.has(key) || cseArrayAnchors.has(key) || rawByCoord.get(key)?.formula !== undefined) {
          canClaim = false;
          break;
        }
      }
    }
    if (!canClaim) {
      if (!isDynamicArray) {
        report.add(exchangeCodes.arrayFormula, `${sheetName}!${record.address} is an array formula. Its text is kept and it is not evaluated.`);
      }
      continue;
    }
    const anchorId = makeId();
    const extent = { rows: area.rows, columns: area.columns };
    if (isDynamicArray) {
      anchorSpills.set(cellKey(record), { id: anchorId, extent });
    } else {
      cseArrayAnchors.set(cellKey(record), { id: anchorId, extent });
    }
    for (let r = area.row; r < area.row + area.rows; r++) {
      for (let c = area.column; c < area.column + area.columns; c++) {
        if (r === record.row && c === record.column) continue;
        spillOwnerByCoord.set(cellKey({ row: r, column: c }), { ownerId: anchorId, row: r, column: c });
      }
    }
  }

  for (const record of rawCells) {
    if (record.formula?.kind !== 'dataTable') continue;
    const anchorKey = cellKey(record);
    const area = record.formula.ref
      ? parseArea(record.formula.ref)
      : { row: record.row, column: record.column, rows: 1, columns: 1 };
    const reportInvalid = (reason: string) => {
      invalidDataTableCoords.add(anchorKey);
      report.add(exchangeCodes.unsupportedFormulas,
        `${sheetName}!${record.address} data table could not be represented as a live formula (${reason}); cached values were kept as static constants.`);
    };
    if (record.formula.del1 || record.formula.del2) {
      reportInvalid('deleted input reference');
      continue;
    }
    const rawR1 = record.formula.r1?.trim();
    const rawR2 = record.formula.r2?.trim();
    const rowInputRaw = record.formula.dt2D ? rawR1 : (record.formula.dtr ? rawR1 : undefined);
    const colInputRaw = record.formula.dt2D ? rawR2 : (!record.formula.dtr ? rawR1 : undefined);
    const rowCoord = rowInputRaw ? parseInputCell(rowInputRaw, columnIndex, documentLimits) : undefined;
    const colCoord = colInputRaw ? parseInputCell(colInputRaw, columnIndex, documentLimits) : undefined;
    if ((rowInputRaw && !rowCoord) || (colInputRaw && !colCoord) || (!rowCoord && !colCoord)) {
      reportInvalid('unsupported or invalid input cell reference');
      continue;
    }
    if (record.formula.dt2D && (!rowCoord || !colCoord)) {
      reportInvalid('2-D data table missing row or column input');
      continue;
    }
    const validArea = area !== undefined &&
      area.row === record.row &&
      area.column === record.column &&
      area.row >= 2 &&
      area.column >= 2 &&
      area.rows >= 1 && area.columns >= 1 &&
      area.rows * area.columns <= 100_000 &&
      area.row + area.rows - 1 <= documentLimits.rows &&
      area.column + area.columns - 1 <= documentLimits.columns;
    if (!validArea) {
      reportInvalid('invalid data table bounds');
      continue;
    }
    const conflictsWithStructure =
      merges.some(merge => overlaps(merge, area)) ||
      tables.some(table => table.isTable && !table.area.invalid && table.area.sheetId === sheetId && overlaps(table.area, area));
    let canClaim = !conflictsWithStructure;
    for (let r = area.row; r < area.row + area.rows && canClaim; r++) {
      for (let c = area.column; c < area.column + area.columns; c++) {
        const key = cellKey({ row: r, column: c });
        if (r === record.row && c === record.column) {
          if (spillOwnerByCoord.has(key) || anchorSpills.has(key) || cseArrayAnchors.has(key) || dataTableAnchors.has(key)) {
            canClaim = false;
            break;
          }
          continue;
        }
        if (spillOwnerByCoord.has(key) || anchorSpills.has(key) || cseArrayAnchors.has(key) || dataTableAnchors.has(key) || rawByCoord.get(key)?.formula !== undefined) {
          canClaim = false;
          break;
        }
      }
    }
    if (!canClaim) {
      reportInvalid('overlapping range or structure');
      continue;
    }
    const rowInput = rowInputRaw ? rowInputRaw.replaceAll('$', '').toUpperCase() : undefined;
    const columnInput = colInputRaw ? colInputRaw.replaceAll('$', '').toUpperCase() : undefined;
    const source = dataTableSource({
      ...(rowInput ? { rowInput } : {}),
      ...(columnInput ? { columnInput } : {}),
    });
    const anchorId = makeId();
    dataTableAnchors.set(anchorKey, { id: anchorId, extent: { rows: area.rows, columns: area.columns }, source });
    for (let r = area.row; r < area.row + area.rows; r++) {
      for (let c = area.column; c < area.column + area.columns; c++) {
        if (r === record.row && c === record.column) continue;
        spillOwnerByCoord.set(cellKey({ row: r, column: c }), { ownerId: anchorId, row: r, column: c });
      }
    }
  }

  const cells: CellDocument[] = [];
  const emittedCoords = new Set<number>();
  for (const record of rawCells) {
    const rawStyle = styles.cellStyle(record.styleIndex);
    const hasAxisStyle = styledRows.has(record.row) || styledColumns.has(record.column);
    const style = rawStyle ?? (record.styleIndex !== undefined && hasAxisStyle ? {} : undefined);
    const effectiveStyleIndex = record.styleIndex ?? dimensions.rowStyleByIndex.get(record.row) ?? dimensions.colStyleByIndex.get(record.column);
    const dateFormatted = styles.isDateFormatted(effectiveStyleIndex);
    const coord = cellKey(record);
    const spillOwner = spillOwnerByCoord.get(coord)?.ownerId;
    const anchorSpill = anchorSpills.get(coord);
    const cseAnchor = cseArrayAnchors.get(coord);
    const dataTableAnchor = dataTableAnchors.get(coord);
    const isInvalidDataTable = invalidDataTableCoords.has(coord);
    let cache: CellCache | undefined;
    let content: CellDocument['content'];
    let requiresExternal = false;
    let isMalformed = false;
    let importedRuns: readonly CellTextRun[] | undefined;

    if (dataTableAnchor) {
      content = { kind: 'formula', source: dataTableAnchor.source, arrayExtent: dataTableAnchor.extent };
      cache = readCellCacheValue(record, shared, use1904, dateFormatted, report);
    } else if (isInvalidDataTable) {
      const cached = readCellCacheValue(record, shared, use1904, dateFormatted, report, true);
      content = cached && cached.kind !== 'error'
        ? (cached.kind === 'number' ? { kind: 'number', value: cached.value }
          : cached.kind === 'boolean' ? { kind: 'boolean', value: cached.value }
            : { kind: 'text', value: cached.value })
        : (cached?.kind === 'error' ? { kind: 'text', value: cached.value } : { kind: 'blank' });
    } else if (record.formula) {
      let text = record.formula.text;
      if (text === undefined && record.formula.kind === 'shared' && record.formula.si) {
        const master = masters.get(record.formula.si);
        if (!master?.formula?.text) {
          throw new PackageException(`Formula text at ${sheetName}!${record.address} was empty. It was not replaced with zero.`);
        }
        const shifted = sharedFormulaText(master.formula.text, record.row - master.row, record.column - master.column);
        if (shifted === undefined) {
          report.add(exchangeCodes.sharedFormula,
            'Shared formulas that could not be translated keep their master text and are not evaluated.');
          text = master.formula.text;
          requiresExternal = true;
        } else {
          text = shifted;
        }
      }
      if (text === undefined || text.trim() === '') {
        throw new PackageException(`Formula text at ${sheetName}!${record.address} was empty. It was not replaced with zero.`);
      }
      const normalized = stripXlfnPrefixes(text.startsWith('=') ? text.slice(1) : text);
      const isDynamicArray = record.formula.kind === 'array' && record.cm !== undefined && dynamicArrayCm.has(record.cm);
      const isLegacyScalarFormula = record.formula.kind !== 'array' && !cseAnchor &&
        (record.cm === undefined || !dynamicArrayCm.has(record.cm));
      const rawSource = normalizeStructuredReferencesForImport('=' + normalized, tables, sheetId, record.row, record.column);
      const source = isLegacyScalarFormula ? applyLegacyImplicitIntersection(rawSource) : rawSource;
      if (source.length > documentLimits.formulaLength) {
        throw new PackageException(`Formula at ${sheetName}!${record.address} exceeds ${documentLimits.formulaLength} characters. No document was adopted.`);
      }
      content = cseAnchor
        ? { kind: 'formula', source, arrayExtent: cseAnchor.extent }
        : { kind: 'formula', source };
      const isSupportedCse = record.formula.kind === 'array' && cseAnchor !== undefined;
      const formulaStatus = classifyImportedFormula(source, tables, sheetId, record.row, record.column);
      requiresExternal = requiresExternal || (record.formula.kind === 'array' && !isDynamicArray && !isSupportedCse) ||
        formulaStatus === 'unsupported';
      if (!requiresExternal && formulaStatus === 'malformed') {
        isMalformed = true;
      }
      cache = readCellCacheValue(record, shared, use1904, dateFormatted, report);
      if (isMalformed && cache === undefined) {
        cache = { kind: 'error', value: '#NAME?' };
      }
    } else if (spillOwner !== undefined) {
      content = { kind: 'blank' };
      cache = readCellCacheValue(record, shared, use1904, dateFormatted, report, true);
    } else {
      const type = record.type;
      if (type === 's') {
        if (record.value !== undefined && record.value.trim().length > 0) {
          const entry = sharedEntry(record.value, shared);
          content = { kind: 'text', value: entry.text };
          importedRuns = entry.runs;
        } else {
          content = { kind: 'blank' };
        }
      } else if (type === 'inlineStr') {
        if (record.inline !== undefined) {
          content = { kind: 'text', value: record.inline };
          importedRuns = record.inlineRuns;
        } else {
          content = { kind: 'blank' };
        }
      } else if (type === 'str') {
        content = record.value !== undefined ? { kind: 'text', value: record.value } : { kind: 'blank' };
      } else if (type === 'b') {
        content = record.value !== undefined && record.value.trim().length > 0
          ? { kind: 'boolean', value: record.value === '1' || record.value === 'true' }
          : { kind: 'blank' };
      } else if (type === 'e') {
        if (record.value !== undefined && record.value.trim().length > 0) {
          const text = errorValue(record.value);
          report.add(exchangeCodes.constantError, `A constant error ${text} was imported as text, not as zero.`);
          content = { kind: 'text', value: text };
        } else {
          content = { kind: 'blank' };
        }
      } else if (type === 'd') {
        if (record.value !== undefined && record.value.trim().length > 0) {
          report.add(exchangeCodes.dateSerial, 'Date values are stored as 1900 serial numbers plus their number format.');
          content = { kind: 'number', value: workspaceSerial(record.value) };
        } else {
          content = { kind: 'blank' };
        }
      } else if (record.value !== undefined && record.value.trim().length > 0) {
        const value = parseInvariantNumber(record.value, 'XLSX contains an invalid numeric value/cache.');
        content = { kind: 'number', value };
      } else {
        content = { kind: 'blank' };
      }
    }

    const richBase = rawStyle
      ?? styles.cellStyle(dimensions.rowStyleByIndex.get(record.row))
      ?? styles.cellStyle(dimensions.colStyleByIndex.get(record.column));
    const richText = content.kind === 'text'
      ? applyImportedRichText(content.value, importedRuns, richBase, report)
      : undefined;
    if (content.kind === 'blank' && style === undefined && spillOwner === undefined && richText === undefined) continue;
    if (content.kind === 'text' && content.value.length > documentLimits.textLength) {
      throw new PackageException(`Text at ${sheetName}!${record.address} exceeds ${documentLimits.textLength} characters. No document was adopted.`);
    }
    if (cache?.kind === 'text' && cache.value.length > documentLimits.textLength) {
      throw new PackageException(`Text at ${sheetName}!${record.address} exceeds ${documentLimits.textLength} characters. No document was adopted.`);
    }
    if (requiresExternal) {
      report.add(exchangeCodes.unsupportedFormulas,
        'Unsupported/array/external/name formulas retain source and unverified imported caches; they require Excel for calculation.');
    }
    emittedCoords.add(coord);
    const multiCellCse = cseAnchor && cseAnchor.extent.rows * cseAnchor.extent.columns > 1 ? cseAnchor : undefined;
    const multiCellDataTable = dataTableAnchor && dataTableAnchor.extent.rows * dataTableAnchor.extent.columns > 1 ? dataTableAnchor : undefined;
    const canOwnSpill = !requiresExternal && !isMalformed;
    const ownedSpill = canOwnSpill && anchorSpill ? anchorSpill : (multiCellDataTable ?? multiCellCse);
    cells.push({
      id: dataTableAnchor ? dataTableAnchor.id : (cseAnchor ? cseAnchor.id : (canOwnSpill && anchorSpill ? anchorSpill.id : makeId())),
      row: record.row, column: record.column, content,
      ...(style ? { style } : {}),
      ...(richText ? { richText } : {}),
      ...(cache ? { cache } : {}),
      ...(requiresExternal ? { requiresExternalCalculation: true } : {}),
      ...(ownedSpill ? { spillExtent: ownedSpill.extent } : {}),
      ...(spillOwner !== undefined ? { spillOwner, spillKind: 'formula' as const } : {}),
    });
  }

  for (const [coord, info] of spillOwnerByCoord) {
    if (emittedCoords.has(coord)) continue;
    cells.push({
      id: makeId(),
      row: info.row,
      column: info.column,
      content: { kind: 'blank' },
      spillOwner: info.ownerId,
      spillKind: 'formula',
    });
  }

  const freeze = readFreeze(raw, report);
  const rawAutoFilter = readSheetAutoFilter(raw, styles, report);
  const resolvedFilter: SheetFilter | undefined = sheetFilter
    ? (rawAutoFilter && rawAutoFilter.row === sheetFilter.row && rawAutoFilter.column === sheetFilter.column &&
      rawAutoFilter.columns === sheetFilter.columns
      ? {
          ...sheetFilter,
          criteria: sheetFilter.criteria.length > 0 ? sheetFilter.criteria : rawAutoFilter.criteria,
          ...((sheetFilter.sort ?? rawAutoFilter.sort) ? { sort: sheetFilter.sort ?? rawAutoFilter.sort } : {}),
          ...((sheetFilter.sortLevels ?? rawAutoFilter.sortLevels) ? { sortLevels: sheetFilter.sortLevels ?? rawAutoFilter.sortLevels } : {}),
        }
      : sheetFilter)
    : rawAutoFilter;
  const standaloneSortState = !rawAutoFilter ? readWorksheetSortState(raw, styles, report) : undefined;
  const resolvedSortState = standaloneSortState ?? (resolvedFilter?.sortLevels?.length
    ? {
        range: { row: resolvedFilter.row, column: resolvedFilter.column, rows: resolvedFilter.rows, columns: resolvedFilter.columns },
        header: true,
        caseSensitive: false,
        levels: resolvedFilter.sortLevels,
      }
    : undefined);
  const protection = readSheetProtection(raw, report);
  const protectedRanges = readProtectedRanges(raw, makeId, report);
  const importedScenarios = readSheetScenarios(raw, makeId, report);
  if (firstChild(raw, 'controls')) {
    report.add(exchangeCodes.drawings,
      'Unsupported drawing constructs (SmartArt, ActiveX, 3D/WordArt effects, or unsupported media formats) were omitted.');
  }
  const dataValidations = readSheetDataValidations(raw, makeId, report);
  const conditionalFormats = readSheetConditionalFormats(raw, styles, makeId, report);
  const sparklineGroups = readSheetSparklines(raw, makeId, report, themeColors);
  const hyperlinks = readSheetHyperlinks(raw, externalRels, report);
  const pageSetup = readSheetPageSetup(raw, report, definedPrint);

  const sheetPr = firstChild(raw, 'sheetPr');
  const tabColorEl = firstChild(sheetPr, 'tabColor');
  const resolvedTabColor = resolveOoxmlColor(tabColorEl, themeColors);
  const tabColor = resolvedTabColor !== 'default' && resolvedTabColor !== 'loss' ? resolvedTabColor.rgb : undefined;
  const outlinePr = firstChild(sheetPr, 'outlinePr');
  const summaryBelowAttr = attr(outlinePr, 'summaryBelow');
  const summaryRightAttr = attr(outlinePr, 'summaryRight');
  const summaryBelow = !outlinePr || summaryBelowAttr === undefined ? true : isTruthyAttribute(outlinePr, 'summaryBelow');
  const summaryRight = !outlinePr || summaryRightAttr === undefined ? true : isTruthyAttribute(outlinePr, 'summaryRight');
  const outlineSettings = !summaryBelow || !summaryRight ? { summaryBelow, summaryRight } : undefined;

  const resolvedRows = applyAutoRowHeights(
    dimensions.rows,
    dimensions.columns,
    cells,
    merges,
    dimensions.defaultRowHeight,
    dimensions.defaultColumnWidth,
    dimensions.explicitHeightRows,
  );

  return {
    id: sheetId,
    name: sheetName,
    cells,
    rows: resolvedRows,
    columns: dimensions.columns,
    ...(outlineSettings ? { outline: outlineSettings } : {}),
    ...(dimensions.defaultRowHeight !== undefined ? { defaultRowHeight: dimensions.defaultRowHeight } : {}),
    ...(dimensions.defaultColumnWidth !== undefined ? { defaultColumnWidth: dimensions.defaultColumnWidth } : {}),
    ...(tabColor !== undefined ? { tabColor } : {}),
    merges,
    frozenPanes: freeze,
    ...(resolvedFilter ? { filter: resolvedFilter } : {}),
    ...(resolvedSortState ? { sortState: resolvedSortState } : {}),
    ...(dataValidations.length > 0 ? { dataValidations } : {}),
    ...(conditionalFormats.length > 0 ? { conditionalFormats } : {}),
    ...(sparklineGroups.length > 0 ? { sparklineGroups } : {}),
    ...(hyperlinks.length > 0 ? { hyperlinks } : {}),
    ...(pageSetup ? { pageSetup } : {}),
    ...(protection ? { protection } : {}),
    ...(protectedRanges.length > 0 ? { protectedRanges } : {}),
    ...(importedScenarios ? {
      scenarios: importedScenarios.scenarios,
      ...(importedScenarios.scenarioCurrent !== undefined ? { scenarioCurrent: importedScenarios.scenarioCurrent } : {}),
      ...(importedScenarios.scenarioShow !== undefined ? { scenarioShow: importedScenarios.scenarioShow } : {}),
    } : {}),
  };
}

function applyAutoRowHeights(
  rows: SheetDocument['rows'],
  columns: SheetDocument['columns'],
  cells: readonly CellDocument[],
  merges: readonly CellExtent[],
  defaultRowHeight: number | undefined,
  defaultColumnWidth: number | undefined,
  explicitHeightRows: ReadonlySet<number>,
): SheetDocument['rows'] {
  if (cells.length === 0) return rows;
  const colWidthByIdx = new Map<number, number>();
  const colStyleByIdx = new Map<number, CellStyle>();
  for (const col of columns) {
    if (col.size !== undefined) colWidthByIdx.set(col.index, col.size);
    if (col.style !== undefined) colStyleByIdx.set(col.index, col.style);
  }
  const rowStyleByIdx = new Map<number, CellStyle>();
  for (const row of rows) {
    if (row.style !== undefined) rowStyleByIdx.set(row.index, row.style);
  }
  const effectiveDefaultRowHeight = defaultRowHeight ?? 20;
  const fallbackColWidth = defaultColumnWidth ?? 64;
  const autoHeights = new Map<number, number>();

  for (const cell of cells) {
    if (explicitHeightRows.has(cell.row) || cell.content.kind === 'blank') continue;
    const merge = merges.find(m =>
      cell.row >= m.row && cell.row < m.row + m.rows &&
      cell.column >= m.column && cell.column < m.column + m.columns);
    if (merge && merge.rows > 1) continue;

    const style = cell.style ?? rowStyleByIdx.get(cell.row) ?? colStyleByIdx.get(cell.column);
    const baseFontPt = style?.fontSize ?? 11;
    let maxFontPt = baseFontPt;
    if (cell.richText?.length) {
      for (const run of cell.richText) {
        const runPt = run.style?.fontSize ?? baseFontPt;
        if (runPt > maxFontPt) maxFontPt = runPt;
      }
    }

    let lineCount = 1;
    if (cell.content.kind === 'text' && cell.content.value.length > 0) {
      const lines = cell.content.value.split(/\r\n|\r|\n/u);
      if (style?.wrap) {
        const spanCols = merge ? merge.columns : 1;
        let spanWidth = 0;
        for (let c = cell.column; c < cell.column + spanCols; c++) {
          spanWidth += colWidthByIdx.get(c) ?? fallbackColWidth;
        }
        const avail = Math.max(12, spanWidth - 10);
        const avgCharPx = maxFontPt * (4 / 3) * 0.56;
        lineCount = 0;
        for (const line of lines) {
          lineCount += Math.max(1, Math.ceil((line.length * avgCharPx) / avail));
        }
      } else {
        lineCount = lines.length;
      }
    }

    if (maxFontPt <= 11 && lineCount <= 1) continue;
    const needed = Math.min(4096, Math.ceil(maxFontPt * (4 / 3) * 1.3 * lineCount));
    if (needed > effectiveDefaultRowHeight) {
      const prev = autoHeights.get(cell.row) ?? 0;
      if (needed > prev) autoHeights.set(cell.row, needed);
    }
  }

  if (autoHeights.size === 0) return rows;
  const merged = new Map(rows.map(row => [row.index, row]));
  for (const [index, size] of autoHeights) {
    const existing = merged.get(index);
    if (existing) {
      merged.set(index, { ...existing, size });
    } else {
      merged.set(index, { index, size, hidden: false });
    }
  }
  return [...merged.values()].sort((left, right) => left.index - right.index);
}

function readDimensions(raw: Element, usedMaxRow: number, usedMaxColumn: number,
  styles: ReturnType<typeof readStyles>, report: XlsxReport): {
  rows: SheetDocument['rows'];
  columns: SheetDocument['columns'];
  defaultRowHeight?: number;
  defaultColumnWidth?: number;
  rowStyleByIndex: ReadonlyMap<number, number>;
  colStyleByIndex: ReadonlyMap<number, number>;
  explicitHeightRows: ReadonlySet<number>;
} {
  const rows: { index: number; size?: number; hidden?: boolean; style?: CellStyle; outlineLevel?: number; collapsed?: boolean }[] = [];
  const rowStyleByIndex = new Map<number, number>();
  const colStyleByIndex = new Map<number, number>();
  const explicitHeightRows = new Set<number>();
  const sheetFormatPr = firstChild(raw, 'sheetFormatPr');
  const rawDefaultRowHeight = attr(sheetFormatPr, 'defaultRowHeight');
  const parsedDefaultRowHeight = rawDefaultRowHeight === undefined ? undefined : Number(rawDefaultRowHeight);
  const sheetDefaultRowPoints = parsedDefaultRowHeight !== undefined && Number.isFinite(parsedDefaultRowHeight) && parsedDefaultRowHeight > 0
    ? parsedDefaultRowHeight : 15;
  const rawRowPx = sheetDefaultRowPoints / .75;
  if (sheetDefaultRowPoints * 1000 < 4000 || rawRowPx > 4096) {
    report.add(exchangeCodes.dimensionLimits, 'Dimensions outside native bounds were clamped.');
  }
  const defaultRowHeight = Math.min(4096, Math.max(4, rawRowPx));

  const rawDefaultColWidth = attr(sheetFormatPr, 'defaultColWidth');
  const parsedDefaultColWidth = rawDefaultColWidth === undefined ? undefined : Number(rawDefaultColWidth);
  const sheetDefaultColWidth = parsedDefaultColWidth !== undefined && Number.isFinite(parsedDefaultColWidth) && parsedDefaultColWidth > 0
    ? parsedDefaultColWidth : 8.43;
  let defaultColumnWidth: number;
  if (parsedDefaultColWidth !== undefined && Number.isFinite(parsedDefaultColWidth) && parsedDefaultColWidth > 0) {
    const rawColPx = parsedDefaultColWidth < 1 ? parsedDefaultColWidth * 12 : parsedDefaultColWidth * 7 + 5;
    if (rawColPx < 4 || rawColPx > 4096) {
      report.add(exchangeCodes.dimensionLimits, 'Dimensions outside native bounds were clamped.');
    }
    defaultColumnWidth = Math.min(4096, Math.max(4, rawColPx));
  } else {
    defaultColumnWidth = 64;
  }

  const columns = new Map<number, { index: number; size?: number; hidden?: boolean; style?: CellStyle; outlineLevel?: number; collapsed?: boolean }>();
  for (const column of childElements(firstChild(raw, 'cols'), 'col')) {
    const min = Number(attr(column, 'min'));
    const declaredMax = Number(attr(column, 'max') ?? attr(column, 'min'));
    if (!Number.isInteger(min) || !Number.isInteger(declaredMax) || min < 1 || declaredMax < min) {
      throw new PackageException('Column dimensions are outside supported workbook limits. No document was adopted.');
    }
    const colStyleText = attr(column, 'style');
    const colStyleIndex = colStyleText === undefined ? undefined : Number(colStyleText);
    if (colStyleIndex !== undefined && (!Number.isInteger(colStyleIndex) || colStyleIndex < 0)) {
      throw new PackageException('XLSX style index is invalid. No document was adopted.');
    }
    const style = styles.cellStyle(colStyleIndex);
    const outlineRaw = attr(column, 'outlineLevel');
    const parsedOutline = outlineRaw === undefined ? undefined : Number(outlineRaw);
    const outlineLevel = parsedOutline !== undefined && Number.isInteger(parsedOutline) && parsedOutline >= 1 && parsedOutline <= 7
      ? parsedOutline : undefined;
    const collapsed = isTruthyAttribute(column, 'collapsed');
    // Whole-sheet ranges such as min=1 max=16384 record a default width. ClosedXML exposes only
    // columns of the used range, so keep the intersection with used/supported columns unless styled or outlined.
    const isExplicitRange = declaredMax < documentLimits.columns && (isTruthyAttribute(column, 'customWidth') || isTruthyAttribute(column, 'hidden'));
    const max = Math.min(
      declaredMax,
      documentLimits.columns,
      style !== undefined || outlineLevel !== undefined || collapsed || isExplicitRange ? documentLimits.columns : usedMaxColumn,
    );
    if (min > max) continue;
    const hidden = isTruthyAttribute(column, 'hidden');
    const widthText = attr(column, 'width');
    const width = widthText === undefined ? undefined : Number(widthText);
    const pixels = width === undefined || !Number.isFinite(width) ? undefined :
      width < 1 ? width * 12 : width * 7 + 5;
    const differs = width !== undefined && pixels !== undefined && Math.abs(width - sheetDefaultColWidth) > .001;
    if (pixels !== undefined && differs && (pixels < 4 || pixels > 4096)) {
      report.add(exchangeCodes.dimensionLimits, 'Dimensions outside native bounds were clamped.');
    }
    const size = differs ? Math.min(4096, Math.max(4, pixels!)) : undefined;
    for (let index = min; index <= max; index++) {
      if (style !== undefined && colStyleIndex !== undefined) colStyleByIndex.set(index, colStyleIndex);
      if (size === undefined && !hidden && style === undefined && outlineLevel === undefined && !collapsed) continue;
      columns.set(index, {
        index,
        ...(size !== undefined ? { size } : {}),
        hidden,
        ...(style !== undefined ? { style } : {}),
        ...(outlineLevel !== undefined ? { outlineLevel } : {}),
        ...(collapsed ? { collapsed: true } : {}),
      });
    }
  }

  for (const row of childElements(firstChild(raw, 'sheetData'), 'row')) {
    const index = Number(attr(row, 'r'));
    if (!Number.isInteger(index) || index < 1 || index > documentLimits.rows) continue;
    const styleText = attr(row, 's');
    const rowStyleIndex = styleText === undefined ? undefined : Number(styleText);
    if (rowStyleIndex !== undefined && (!Number.isInteger(rowStyleIndex) || rowStyleIndex < 0)) {
      throw new PackageException('XLSX style index is invalid. No document was adopted.');
    }
    const rawRowStyle = styles.cellStyle(rowStyleIndex);
    const style = rawRowStyle ?? (isTruthyAttribute(row, 'customFormat') && rowStyleIndex !== undefined && colStyleByIndex.size > 0 ? {} : undefined);
    if (style !== undefined && rowStyleIndex !== undefined) rowStyleByIndex.set(index, rowStyleIndex);
    const outlineRaw = attr(row, 'outlineLevel');
    const parsedOutline = outlineRaw === undefined ? undefined : Number(outlineRaw);
    const outlineLevel = parsedOutline !== undefined && Number.isInteger(parsedOutline) && parsedOutline >= 1 && parsedOutline <= 7
      ? parsedOutline : undefined;
    const collapsed = isTruthyAttribute(row, 'collapsed');
    if (style === undefined && outlineLevel === undefined && !collapsed && index > usedMaxRow) continue;
    const hidden = isTruthyAttribute(row, 'hidden');
    const heightText = attr(row, 'ht');
    let size: number | undefined;
    if (heightText !== undefined) {
      const height = Number(heightText);
      if (Number.isFinite(height)) explicitHeightRows.add(index);
      if (Number.isFinite(height) && Math.abs(height - sheetDefaultRowPoints) > .001) {
        if (height * 1000 < 4000 || height / .75 > 4096) {
          report.add(exchangeCodes.dimensionLimits, 'Dimensions outside native bounds were clamped.');
        }
        size = Math.min(4096, Math.max(4, height / .75));
      }
    }
    if (size === undefined && !hidden && style === undefined && outlineLevel === undefined && !collapsed) continue;
    rows.push({
      index,
      ...(size !== undefined ? { size } : {}),
      hidden,
      ...(style !== undefined ? { style } : {}),
      ...(outlineLevel !== undefined ? { outlineLevel } : {}),
      ...(collapsed ? { collapsed: true } : {}),
    });
  }
  return {
    rows,
    columns: [...columns.values()].sort((left, right) => left.index - right.index),
    ...(defaultRowHeight !== undefined ? { defaultRowHeight } : {}),
    ...(defaultColumnWidth !== undefined ? { defaultColumnWidth } : {}),
    rowStyleByIndex,
    colStyleByIndex,
    explicitHeightRows,
  };
}

function readFreeze(raw: Element, report: XlsxReport): SheetDocument['frozenPanes'] {
  const sheetView = firstChild(firstChild(raw, 'sheetViews'), 'sheetView');
  const pane = firstChild(sheetView, 'pane');
  if (!pane) return { rows: 0, columns: 0 };
  const state = attr(pane, 'state');
  if (state !== 'frozen' && state !== 'frozenSplit') {
    report.add(exchangeCodes.freezePanes, 'Independent split windows are omitted.');
    return { rows: 0, columns: 0 };
  }
  const count = (name: string): number => {
    const text = attr(pane, name);
    if (text === undefined) return 0;
    const value = Number(text);
    return Number.isInteger(value) && value >= 0 ? value : -1;
  };
  const rows = count('ySplit');
  const columns = count('xSplit');
  if (rows < 0 || columns < 0 || rows > documentLimits.rows - 1 || columns > documentLimits.columns - 1) {
    report.add(exchangeCodes.freezePanes, 'Frozen pane boundaries outside supported workbook bounds are omitted.');
    return { rows: 0, columns: 0 };
  }
  return { rows, columns };
}

function mapOoxmlTableStyle(
  styleName: string,
  customTableStyles?: readonly CustomTableStyle[],
): TableDesign['style'] {
  if (!styleName || /^none$/iu.test(styleName.trim())) return 'None';
  const trimmed = styleName.trim();
  const custom = customTableStyles?.find(s => s.name.toLowerCase() === trimmed.toLowerCase());
  if (custom) return custom.id;
  const exact = normalizeOoxmlTableStyle(trimmed);
  if (exact) return exact;
  if (/(?:light1|medium1|dark1|neutral|grey|gray)$/iu.test(styleName)) return 'TableStyleMedium1';
  if (/green|olive|accent6|(?:light|medium|dark)(?:7|14|21)$/iu.test(styleName)) return 'TableStyleMedium7';
  if (/orange|gold|amber|brown|accent[24]|(?:light|medium|dark)(?:3|5|10|12|17|19)$/iu.test(styleName)) return 'TableStyleMedium3';
  if (/purple|violet|magenta|accent5|(?:light|medium|dark)(?:6|13|20)$/iu.test(styleName)) return 'TableStyleMedium6';
  return 'TableStyleMedium2';
}

function mapOoxmlPivotStyle(
  styleName: string,
  customTableStyles?: readonly CustomTableStyle[],
  customPivotStyles?: readonly import('../../core/pivot-style').CustomPivotStyle[],
): PivotStyleId {
  const trimmed = styleName.trim();
  if (!trimmed) return 'PivotStyleMedium16';
  const customPivot = customPivotStyles?.find(s => s.name.toLowerCase() === trimmed.toLowerCase());
  if (customPivot) return customPivot.id;
  const custom = customTableStyles?.find(s => s.name.toLowerCase() === trimmed.toLowerCase());
  if (custom) return custom.id;
  const exact = normalizeOoxmlPivotStyle(trimmed);
  if (exact) return exact;
  if (/green|olive|accent6|(?:light|medium|dark)(?:7|14|21)$/iu.test(styleName)) return 'PivotStyleMedium7';
  if (/orange|gold|amber|brown|accent[24]|(?:light|medium|dark)(?:3|5|10|12|17|19)$/iu.test(styleName)) return 'PivotStyleMedium3';
  if (/purple|violet|magenta|accent5|(?:light|medium|dark)(?:6|13|20)$/iu.test(styleName)) return 'PivotStyleMedium6';
  return 'PivotStyleMedium16';
}

interface ParsedSheetMeta {
  readonly id: DocumentId;
  readonly name: string;
  readonly kind: SheetKind;
  readonly hidden?: boolean;
  readonly targetPath: string;
  readonly root: Element;
  readonly merges: readonly CellExtent[];
  readonly rels: readonly OoxmlRel[];
}

interface TableDxfOverride {
  readonly sheetId: DocumentId;
  readonly area: { readonly row: number; readonly column: number; readonly rows: number; readonly columns: number };
  readonly headerRow: boolean;
  readonly totalRow: boolean;
  readonly headerDxf?: CellStyle;
  readonly dataDxf?: CellStyle;
  readonly totalsDxf?: CellStyle;
}

function importTables(
  sheetMetas: readonly ParsedSheetMeta[],
  parts: ReadonlyMap<string, Uint8Array>,
  styles: ReturnType<typeof readStyles>,
  report: XlsxReport,
  makeId: IdFactory,
): {
  readonly tables: readonly WorkbookName[];
  readonly filterBySheetId: ReadonlyMap<DocumentId, SheetFilter>;
  readonly importedTableParts: ReadonlySet<string>;
  readonly tableDxfOverrides: readonly TableDxfOverride[];
} {
  const tables: WorkbookName[] = [];
  const usedNames = new Set<string>();
  const filterBySheetId = new Map<DocumentId, SheetFilter>();
  const importedTableParts = new Set<string>();
  const tableDxfOverrides: TableDxfOverride[] = [];

  for (const sheetMeta of sheetMetas) {
    const referencedTableRids = new Set(
      childElements(firstChild(sheetMeta.root, 'tableParts'), 'tablePart')
        .map(el => relationshipId(el))
        .filter((rid): rid is string => Boolean(rid)),
    );
    const seenTargets = new Set<string>();
    for (const rel of sheetMeta.rels) {
      const isTableRel = rel.type.toLowerCase().endsWith('/table') || referencedTableRids.has(rel.id);
      if (!isTableRel) continue;
      const key = rel.target.toLowerCase();
      if (seenTargets.has(key)) continue;
      seenTargets.add(key);

      const tableBytes = parts.get(key);
      if (!tableBytes) continue;
      try {
        const parsed = parseXmlPart(tableBytes, `Table ${rel.target}`);
        const root = parsed.root;
        if (root.localName !== 'table') continue;
        const name = (attr(root, 'displayName') ?? attr(root, 'name') ?? '').trim();
        const ref = attr(root, 'ref');
        const area = ref ? parseArea(ref) : undefined;
        if (!name || !area || !isValidWorkbookIdentifier(name)) continue;
        const nameKey = ordinalNameKey(name);
        if (usedNames.has(nameKey) || usedNames.has(name.toUpperCase())) continue;
        if (area.row + area.rows - 1 > documentLimits.rows || area.column + area.columns - 1 > documentLimits.columns) continue;
        if (sheetMeta.merges.some(merge => overlaps(merge, area))) continue;
        if (tables.some(existing => existing.area.sheetId === sheetMeta.id && overlaps(existing.area, area))) continue;

        const headerRow = attr(root, 'headerRowCount') !== '0';
        const totalsCount = Number(attr(root, 'totalsRowCount') ?? '0');
        const totalRow = Number.isInteger(totalsCount) && totalsCount > 0;
        if (totalRow && area.rows < (headerRow ? 2 : 1)) continue;

        const filterButton = headerRow && Boolean(firstChild(root, 'autoFilter'));
        const styleInfo = firstChild(root, 'tableStyleInfo');
        const style = mapOoxmlTableStyle(attr(styleInfo, 'name') ?? '', styles.customTableStyles);
        const base = newTableDesign;
        const design: TableDesign = {
          style,
          headerRow,
          totalRow,
          firstColumn: styleInfo ? isTruthyAttribute(styleInfo, 'showFirstColumn') : base.firstColumn,
          lastColumn: styleInfo ? isTruthyAttribute(styleInfo, 'showLastColumn') : base.lastColumn,
          bandedRows: styleInfo && attr(styleInfo, 'showRowStripes') !== undefined
            ? isTruthyAttribute(styleInfo, 'showRowStripes')
            : base.bandedRows,
          bandedColumns: styleInfo ? isTruthyAttribute(styleInfo, 'showColumnStripes') : base.bandedColumns,
          filterButton,
        };

        let headerLabels: string[] | undefined;
        if (!headerRow) {
          const cols = childElements(firstChild(root, 'tableColumns'), 'tableColumn')
            .map(col => (attr(col, 'name') ?? '').trim());
          if (cols.length !== area.columns || cols.some(c => !c) || new Set(cols.map(ordinalNameKey)).size !== cols.length) {
            continue;
          }
          headerLabels = cols;
        }

        const tableEntry: WorkbookName = {
          id: makeId(),
          name,
          area: { sheetId: sheetMeta.id, ...area },
          isTable: true,
          design,
          ...(headerLabels ? { headerLabels } : {}),
        };
        validateExtent(tableEntry.area);
        tables.push(tableEntry);
        usedNames.add(nameKey);
        usedNames.add(name.toUpperCase());
        importedTableParts.add(key);

        const parseDxfAttr = (attrName: string): CellStyle | undefined => {
          const raw = attr(root, attrName);
          if (raw === undefined || !/^\d+$/u.test(raw)) return undefined;
          return styles.dxfStyle(Number(raw));
        };
        const headerDxf = headerRow ? parseDxfAttr('headerRowDxfId') : undefined;
        const dataDxf = parseDxfAttr('dataDxfId');
        const totalsDxf = totalRow ? parseDxfAttr('totalsRowDxfId') : undefined;
        if (headerDxf || dataDxf || totalsDxf) {
          tableDxfOverrides.push({
            sheetId: sheetMeta.id,
            area,
            headerRow,
            totalRow,
            ...(headerDxf && { headerDxf }),
            ...(dataDxf && { dataDxf }),
            ...(totalsDxf && { totalsDxf }),
          });
        }

        if (headerRow && filterButton && !filterBySheetId.has(sheetMeta.id)) {
          const parsedAf = readAutoFilterElement(firstChild(root, 'autoFilter'), styles, report, firstChild(root, 'sortState'));
          filterBySheetId.set(sheetMeta.id, {
            row: area.row,
            column: area.column,
            rows: Math.max(1, area.rows - (totalRow ? 1 : 0)),
            columns: area.columns,
            criteria: parsedAf?.criteria ?? [],
            ...(parsedAf?.sort ? { sort: parsedAf.sort } : {}),
            ...(parsedAf?.sortLevels ? { sortLevels: parsedAf.sortLevels } : {}),
          });
        }
      } catch {
        // Leave unparseable tables unimported so the caller reports tables omission cleanly.
      }
    }
  }
  return { tables, filterBySheetId, importedTableParts, tableDxfOverrides };
}

const ooxmlPivotAggregationMap: Readonly<Record<string, PivotAggregation>> = {
  sum: 'sum',
  count: 'count',
  average: 'average',
  max: 'max',
  min: 'min',
  product: 'product',
  countnums: 'countNumbers',
  stddev: 'stdDev',
  stddevp: 'stdDevp',
  var: 'var',
  varp: 'varp',
};

const ooxmlShowAsMap: Readonly<Record<string, PivotShowValuesAs>> = {
  normal: 'none',
  percentoftotal: 'percentOfGrandTotal',
  percentofcol: 'percentOfColumnTotal',
  percentofrow: 'percentOfRowTotal',
  percentofparentrow: 'percentOfParentRowTotal',
  percentofparentcol: 'percentOfParentColumnTotal',
  percent: 'percentOf',
  difference: 'differenceFrom',
  percentdiff: 'percentDifferenceFrom',
  runtotal: 'runningTotalIn',
  rankascending: 'rankAscending',
  rankdescending: 'rankDescending',
  index: 'index',
};

function sharedItemLabel(element: Element): string {
  const tag = element.localName;
  if (tag === 'm') return '(blank)';
  if (tag === 'b') return isTruthyAttribute(element, 'v') ? 'TRUE' : 'FALSE';
  const v = attr(element, 'v');
  if (v === undefined || v === '') return '(blank)';
  if (tag === 'd') {
    const match = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2})(?:\.(\d+))?)?/u.exec(v);
    if (match) {
      const y = Number(match[1]);
      const m = Number(match[2]);
      const d = Number(match[3]);
      const hh = Number(match[4] ?? 0);
      const mm = Number(match[5] ?? 0);
      const ss = Number(match[6] ?? 0);
      const frac = match[7] ? Number(`0.${match[7]}`) * 1000 : 0;
      const serial = (Date.UTC(y, m - 1, d, hh, mm, ss) + frac) / 86_400_000 + 25_569;
      return String(Math.abs(serial - Math.round(serial)) < 1e-9 ? Math.round(serial) : serial);
    }
  }
  return v;
}

function importPivotTables(
  initialDocument: WorkbookDocument,
  sheetMetas: readonly ParsedSheetMeta[],
  parts: ReadonlyMap<string, Uint8Array>,
  styles: ReturnType<typeof readStyles>,
  makeId: IdFactory,
): { readonly document: WorkbookDocument; readonly importedPivotParts: ReadonlySet<string> } {
  let document = initialDocument;
  const importedPivotParts = new Set<string>();

  for (const sheetMeta of sheetMetas) {
    for (const rel of sheetMeta.rels) {
      if (!rel.type.toLowerCase().endsWith('/pivottable')) continue;
      const pivotPartKey = rel.target.toLowerCase();
      if (importedPivotParts.has(pivotPartKey)) continue;
      const pivotBytes = parts.get(pivotPartKey);
      if (!pivotBytes) continue;

      try {
        const pivotParsed = parseXmlPart(pivotBytes, `PivotTable ${rel.target}`);
        const root = pivotParsed.root;
        if (root.localName !== 'pivotTableDefinition') continue;

        const locationEl = firstChild(root, 'location');
        const locRef = attr(locationEl, 'ref');
        const locArea = locRef ? parseArea(locRef) : undefined;
        if (!locArea || locArea.row + locArea.rows - 1 > documentLimits.rows ||
          locArea.column + locArea.columns - 1 > documentLimits.columns) continue;
        const rowPageCount = Math.max(0, Number.parseInt(attr(locationEl, 'rowPageCount') ?? '0', 10) || 0);
        const colPageCount = Math.max(0, Number.parseInt(attr(locationEl, 'colPageCount') ?? '0', 10) || 0);
        const targetRow = rowPageCount > 0 ? Math.max(1, locArea.row - rowPageCount - 1) : locArea.row;
        const stripArea = rowPageCount > 0
          ? {
              row: targetRow,
              column: locArea.column,
              rows: (locArea.row + locArea.rows) - targetRow,
              columns: Math.max(locArea.columns, Math.max(2, colPageCount * 3 - 1)),
            }
          : locArea;

        const pivotRels = readRelationships(parts, rel.target);
        const cacheRel = pivotRels.find(r => r.type.toLowerCase().endsWith('/pivotcachedefinition'));
        if (!cacheRel) continue;
        const cacheBytes = parts.get(cacheRel.target.toLowerCase());
        if (!cacheBytes) continue;
        const cacheParsed = parseXmlPart(cacheBytes, `PivotCache ${cacheRel.target}`);
        const cacheRoot = cacheParsed.root;
        if (cacheRoot.localName !== 'pivotCacheDefinition') continue;

        const cacheSource = firstChild(cacheRoot, 'cacheSource');
        const cacheSourceType = attr(cacheSource, 'type');
        let source: PivotSource | undefined;
        if (cacheSourceType === 'worksheet') {
          const wsSource = firstChild(cacheSource, 'worksheetSource');
          if (!wsSource) continue;
          const wsTableName = attr(wsSource, 'name')?.trim();
          const wsSheetName = attr(wsSource, 'sheet')?.trim();
          const wsRef = attr(wsSource, 'ref')?.trim();
          if (wsTableName) {
            const tbl = document.names.find(n => n.isTable && !n.area.invalid && ordinalNameKey(n.name) === ordinalNameKey(wsTableName));
            if (tbl) source = { kind: 'table', tableId: tbl.id };
          }
          if (!source && wsSheetName && wsRef) {
            const srcSheet = document.sheets.find(s => ordinalNameKey(s.name) === ordinalNameKey(wsSheetName));
            const srcArea = parseArea(wsRef);
            if (srcSheet && srcArea) {
              source = { kind: 'range', area: { sheetId: srcSheet.id, ...srcArea } };
            }
          }
        } else if (cacheSourceType === 'consolidation') {
          const consEl = firstChild(cacheSource, 'consolidation');
          if (!consEl) continue;
          const pageLists = childElements(firstChild(consEl, 'pages'), 'page').map(pg =>
            childElements(pg, 'pageItem').map(pi => attr(pi, 'name') ?? ''),
          );
          const rangeSets: PivotConsolidationRangeSet[] = [];
          for (const rsEl of childElements(firstChild(consEl, 'rangeSets'), 'rangeSet')) {
            const rsSheetName = attr(rsEl, 'sheet')?.trim();
            const rsRef = attr(rsEl, 'ref')?.trim();
            if (!rsSheetName || !rsRef) continue;
            const srcSheet = document.sheets.find(s => ordinalNameKey(s.name) === ordinalNameKey(rsSheetName));
            const srcArea = parseArea(rsRef);
            if (!srcSheet || !srcArea) continue;
            const pageItems: string[] = [];
            for (let p = 0; p < pageLists.length && p < 4; p++) {
              const idxAttr = attr(rsEl, `i${p + 1}`);
              const idx = idxAttr !== undefined && /^\d+$/u.test(idxAttr) ? Number(idxAttr) : -1;
              const label = pageLists[p]![idx];
              if (label !== undefined) pageItems.push(label);
            }
            rangeSets.push({
              area: { sheetId: srcSheet.id, ...srcArea },
              ...(pageItems.length > 0 ? { pageItems } : {}),
            });
          }
          if (rangeSets.length > 0) {
            const cfNames = childElements(firstChild(cacheRoot, 'cacheFields'), 'cacheField')
              .map(cf => (attr(cf, 'name') ?? '').trim());
            const pageFieldNames = cfNames.slice(3).filter(Boolean);
            source = {
              kind: 'consolidation',
              rangeSets,
              ...(pageFieldNames.length > 0 ? { pageFieldNames } : {}),
            };
          }
        } else {
          continue;
        }
        if (!source) continue;

        const isoDateToSerial = (iso: string | undefined): number | undefined => {
          if (!iso) return undefined;
          const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2})(?:\.(\d+))?)?/u.exec(iso);
          if (!m) return undefined;
          const frac = m[7] ? Number(`0.${m[7]}`) * 1000 : 0;
          const serial = (Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4] ?? 0), Number(m[5] ?? 0), Number(m[6] ?? 0)) + frac) / 86_400_000 + 25_569;
          return Math.abs(serial - Math.round(serial)) < 1e-9 ? Math.round(serial) : serial;
        };
        const cacheFieldEls = childElements(firstChild(cacheRoot, 'cacheFields'), 'cacheField');
        const cacheFields = cacheFieldEls.map(cf => ({
          name: (attr(cf, 'name') ?? '').trim(),
          formula: attr(cf, 'formula')?.trim(),
          sharedItems: childElements(firstChild(cf, 'sharedItems')).map(sharedItemLabel),
        }));
        if (cacheFields.length === 0) continue;
        const calculatedFields = cacheFields
          .filter(cf => cf.name && cf.formula)
          .map(cf => ({ name: cf.name, formula: cf.formula! }));
        const validGroupBy = new Set<PivotGroupBy>(['years', 'quarters', 'months', 'days', 'hours', 'minutes', 'seconds', 'range']);
        const fieldGroups: PivotFieldGroup[] = [];
        for (let ci = 0; ci < cacheFieldEls.length; ci++) {
          const cfEl = cacheFieldEls[ci]!;
          const name = cacheFields[ci]!.name;
          const fgEl = firstChild(cfEl, 'fieldGroup');
          if (!fgEl || !name) continue;
          const rangePr = firstChild(fgEl, 'rangePr');
          if (!rangePr) continue;
          const baseIdxText = attr(fgEl, 'base');
          const baseIdx = baseIdxText !== undefined && /^\d+$/u.test(baseIdxText) ? Number(baseIdxText) : -1;
          const baseField = baseIdx >= 0 ? cacheFields[baseIdx]?.name : name;
          if (!baseField) continue;
          const rawGroupBy = (attr(rangePr, 'groupBy') ?? 'range').toLowerCase() as PivotGroupBy;
          const groupBy: PivotGroupBy = validGroupBy.has(rawGroupBy) ? rawGroupBy : 'range';
          const startNum = attr(rangePr, 'startNum');
          const endNum = attr(rangePr, 'endNum');
          const interval = attr(rangePr, 'groupInterval');
          const start = groupBy === 'range'
            ? (startNum !== undefined && Number.isFinite(Number(startNum)) ? Number(startNum) : undefined)
            : isoDateToSerial(attr(rangePr, 'startDate'));
          const end = groupBy === 'range'
            ? (endNum !== undefined && Number.isFinite(Number(endNum)) ? Number(endNum) : undefined)
            : isoDateToSerial(attr(rangePr, 'endDate'));
          const step = interval !== undefined && Number.isFinite(Number(interval)) ? Number(interval) : undefined;
          fieldGroups.push({
            name,
            baseField,
            groupBy,
            ...(start !== undefined && { start }),
            ...(end !== undefined && { end }),
            ...(step !== undefined && { step }),
          });
        }

        const pivotFieldEls = childElements(firstChild(root, 'pivotFields'), 'pivotField');
        const parsedFields = cacheFields.map((cf, index) => {
          const pf = pivotFieldEls[index];
          const sortType = attr(pf, 'sortType');
          const sortDir = sortType === 'descending' ? ('desc' as const)
            : sortType === 'ascending' ? ('asc' as const) : undefined;
          let sortByValueIndex: number | undefined;
          const sortScopeRefs: { readonly fieldIndex: number; readonly itemIndex: number }[] = [];
          const autoSortEl = firstChild(pf, 'autoSortScope');
          if (autoSortEl) {
            const pivotArea = firstChild(autoSortEl, 'pivotArea');
            for (const refEl of childElements(firstChild(pivotArea, 'references'), 'reference')) {
              const refFldText = attr(refEl, 'field');
              if (refFldText === undefined) continue;
              const refFld = Number(refFldText);
              const xEl = firstChild(refEl, 'x');
              const xValText = attr(xEl, 'v');
              const xVal = xValText !== undefined && /^\d+$/u.test(xValText) ? Number(xValText) : 0;
              if (refFld === 4294967294 || refFld === -2) {
                sortByValueIndex = xVal;
              } else if (refFld >= 0) {
                sortScopeRefs.push({ fieldIndex: refFld, itemIndex: xVal });
              }
            }
          }
          const sort = sortDir ? ({ direction: sortDir } as const) : undefined;
          const subtotal = attr(pf, 'defaultSubtotal') === '0' ? ('none' as const) : undefined;
          const subtotalBottom = attr(pf, 'subtotalTop') === '0';
          const numFmtIdText = attr(pf, 'numFmtId');
          const numFmtId = numFmtIdText !== undefined && /^\d+$/u.test(numFmtIdText) ? Number(numFmtIdText) : undefined;
          const numberFormat = styles.numberFormatForId(numFmtId);
          const hiddenSet = new Set<string>();
          const collapsedItems: string[] = [];
          const itemOrder: string[] = [];
          const seenOrder = new Set<string>();
          for (const itemEl of childElements(firstChild(pf, 'items'), 'item')) {
            const xText = attr(itemEl, 'x');
            if (xText === undefined || !/^\d+$/u.test(xText)) continue;
            const label = cf.sharedItems[Number(xText)];
            if (label === undefined) continue;
            if (isTruthyAttribute(itemEl, 'h')) hiddenSet.add(label);
            if (attr(itemEl, 'sd') === '0') collapsedItems.push(label);
            const lower = label.toLowerCase();
            if (!seenOrder.has(lower)) {
              seenOrder.add(lower);
              itemOrder.push(label);
            }
          }
          return {
            fieldName: cf.name,
            sharedItems: cf.sharedItems,
            sort,
            sortByValueIndex,
            sortScopeRefs: sortScopeRefs.length > 0 ? sortScopeRefs : undefined,
            subtotal,
            subtotalBottom,
            numberFormat,
            hiddenItems: hiddenSet.size > 0 ? [...hiddenSet] : undefined,
            collapsedItems: collapsedItems.length > 0 ? collapsedItems : undefined,
            itemOrder: itemOrder.length > 0 ? itemOrder : undefined,
          };
        });

        const values: PivotValueField[] = [];
        const dataFieldEls = childElements(firstChild(root, 'dataFields'), 'dataField');
        for (const dfEl of dataFieldEls) {
          const fld = Number(attr(dfEl, 'fld'));
          const pf = parsedFields[fld];
          if (!pf?.fieldName) continue;
          const agg = ooxmlPivotAggregationMap[(attr(dfEl, 'subtotal') ?? 'sum').toLowerCase()] ?? 'sum';
          const showAsRaw = attr(dfEl, 'showDataAs')?.toLowerCase();
          const showValuesAs = showAsRaw ? ooxmlShowAsMap[showAsRaw] : undefined;
          const baseFieldIdxText = attr(dfEl, 'baseField');
          const baseFieldIdx = baseFieldIdxText !== undefined && /^-?\d+$/u.test(baseFieldIdxText) ? Number(baseFieldIdxText) : -1;
          const baseFieldName = baseFieldIdx >= 0 ? parsedFields[baseFieldIdx]?.fieldName : undefined;
          const baseItemIdxText = attr(dfEl, 'baseItem');
          const baseItemIdx = baseItemIdxText !== undefined && /^\d+$/u.test(baseItemIdxText) ? Number(baseItemIdxText) : -1;
          const baseItemName = baseItemIdx === 1048832 ? '(previous)'
            : baseItemIdx === 1048833 ? '(next)'
            : (baseFieldIdx >= 0 && baseItemIdx >= 0 ? parsedFields[baseFieldIdx]?.sharedItems[baseItemIdx] : undefined);
          const numFmtText = attr(dfEl, 'numFmtId');
          const numFmtId = numFmtText !== undefined && /^\d+$/u.test(numFmtText) ? Number(numFmtText) : undefined;
          const numberFormat = styles.numberFormatForId(numFmtId);
          const rawName = attr(dfEl, 'name')?.trim();
          const defaultLabel = defaultPivotValueLabel(pf.fieldName, agg);
          values.push({
            id: makeId(),
            fieldName: pf.fieldName,
            ...(rawName && rawName !== defaultLabel && { customName: rawName }),
            aggregation: agg,
            ...(showValuesAs && showValuesAs !== 'none' && { showValuesAs }),
            ...(showValuesAs && showValuesAs !== 'none' && baseFieldName && { baseField: baseFieldName }),
            ...(showValuesAs && showValuesAs !== 'none' && baseItemName && { baseItem: baseItemName }),
            ...(numberFormat && { numberFormat }),
          });
        }

        // Apply PivotTable <formats><format dxfId="..."> data-area number format overrides
        let dataAreaNumberFormat: string | undefined;
        for (const fmtEl of childElements(firstChild(root, 'formats'), 'format')) {
          const dxfIdAttr = attr(fmtEl, 'dxfId');
          const dxfId = dxfIdAttr !== undefined && /^\d+$/u.test(dxfIdAttr) ? Number(dxfIdAttr) : undefined;
          if (dxfId === undefined) continue;
          const pa = firstChild(fmtEl, 'pivotArea');
          if (!pa) continue;
          if (
            attr(pa, 'dataOnly') === '0' ||
            attr(pa, 'labelOnly') === '1' ||
            attr(pa, 'grandRow') === '1' ||
            attr(pa, 'grandCol') === '1' ||
            childElements(firstChild(pa, 'references')).length > 0
          ) {
            continue;
          }
          const dxf = styles.dxfStyle(dxfId);
          if (dxf?.numberFormat) {
            dataAreaNumberFormat = dxf.numberFormat;
          }
        }
        if (dataAreaNumberFormat) {
          for (let i = 0; i < values.length; i++) {
            values[i] = { ...values[i]!, numberFormat: dataAreaNumberFormat };
          }
        } else {
          for (let i = 0; i < values.length; i++) {
            if (values[i]!.numberFormat === undefined) {
              values[i] = { ...values[i]!, numberFormat: 'General' };
            }
          }
        }

        const labelFiltersByField = new Map<string, PivotAxisField['labelFilter']>();
        const valueFiltersByField = new Map<string, PivotAxisField['valueFilter']>();
        const ooxmlLabelOpMap: Readonly<Record<string, NonNullable<PivotAxisField['labelFilter']>['op']>> = {
          captionequal: 'equals',
          captionnotequal: 'notEquals',
          captionbeginswith: 'beginsWith',
          captionnotbeginswith: 'notBeginsWith',
          captionendswith: 'endsWith',
          captionnotendswith: 'notEndsWith',
          captioncontains: 'contains',
          captionnotcontains: 'notContains',
          captiongreaterthan: 'greaterThan',
          captiongreaterthanorequal: 'greaterThanOrEqual',
          captionlessthan: 'lessThan',
          captionlessthanorequal: 'lessThanOrEqual',
          captionbetween: 'between',
          captionnotbetween: 'notBetween',
        };
        const ooxmlValueOpMap: Readonly<Record<string, Extract<NonNullable<PivotAxisField['valueFilter']>, { kind: 'comparison' }>['op']>> = {
          valueequal: 'equals',
          valuenotequal: 'notEquals',
          valuegreaterthan: 'greaterThan',
          valuegreaterthanorequal: 'greaterThanOrEqual',
          valuelessthan: 'lessThan',
          valuelessthanorequal: 'lessThanOrEqual',
          valuebetween: 'between',
          valuenotbetween: 'notBetween',
        };
        for (const fEl of childElements(firstChild(root, 'filters'), 'filter')) {
          const fldIdx = Number(attr(fEl, 'fld'));
          const pf = parsedFields[fldIdx];
          if (!pf?.fieldName) continue;
          const fType = (attr(fEl, 'type') ?? '').toLowerCase();
          const iMeasureFld = Number(attr(fEl, 'iMeasureFld') ?? '0');
          const vf = values[iMeasureFld] ?? values[0];
          const fCol = firstChild(firstChild(fEl, 'autoFilter'), 'filterColumn');
          if (fType === 'count' || fType === 'percent' || fType === 'sum') {
            const top10 = firstChild(fCol, 'top10');
            if (!top10 || !vf) continue;
            const rawVal = Number(attr(top10, 'val') ?? attr(top10, 'filterVal') ?? '10');
            const isBottom = attr(top10, 'top') === '0';
            const mode = fType === 'percent' ? 'percent' : fType === 'sum' ? 'sum' : 'items';
            valueFiltersByField.set(pf.fieldName, {
              kind: 'topN',
              direction: isBottom ? 'bottom' : 'top',
              count: Number.isFinite(rawVal) ? rawVal : 10,
              mode,
              valueFieldId: vf.id,
            });
          } else if (fType in ooxmlValueOpMap && vf) {
            const customFilters = childElements(firstChild(fCol, 'customFilters'), 'customFilter');
            const v1 = Number(attr(customFilters[0], 'val') ?? '0');
            const v2Raw = attr(customFilters[1], 'val');
            const v2 = v2Raw !== undefined ? Number(v2Raw) : undefined;
            if (!Number.isFinite(v1)) continue;
            valueFiltersByField.set(pf.fieldName, {
              kind: 'comparison',
              op: ooxmlValueOpMap[fType]!,
              valueFieldId: vf.id,
              value: v1,
              ...(v2 !== undefined && Number.isFinite(v2) && { value2: v2 }),
            });
          } else if (fType in ooxmlLabelOpMap) {
            const customFilters = childElements(firstChild(fCol, 'customFilters'), 'customFilter');
            const stripWildcards = (s: string) => s.replace(/^\*|\*$/gu, '');
            const s1 = stripWildcards(attr(customFilters[0], 'val') ?? attr(fEl, 'stringValue1') ?? '');
            const s2Raw = attr(customFilters[1], 'val') ?? attr(fEl, 'stringValue2');
            labelFiltersByField.set(pf.fieldName, {
              op: ooxmlLabelOpMap[fType]!,
              value: s1,
              ...(s2Raw !== undefined && { value2: stripWildcards(s2Raw) }),
            });
          }
        }

        const buildAxisField = (pf: (typeof parsedFields)[number]): PivotAxisField => {
          const byValueField = pf.sortByValueIndex !== undefined ? values[pf.sortByValueIndex] : undefined;
          const byScope = pf.sortScopeRefs
            ?.map(sr => {
              const scopePf = parsedFields[sr.fieldIndex];
              const itemLabel = scopePf?.sharedItems[sr.itemIndex];
              return scopePf?.fieldName && itemLabel !== undefined
                ? { fieldName: scopePf.fieldName, itemLabel }
                : undefined;
            })
            .filter((x): x is { readonly fieldName: string; readonly itemLabel: string } => x !== undefined);
          const sort: PivotAxisField['sort'] = pf.sort
            ? {
              direction: pf.sort.direction,
              ...(byValueField && { byValueFieldId: byValueField.id }),
              ...(byScope && byScope.length > 0 && { byScope }),
            }
            : undefined;
          const labelFilter = labelFiltersByField.get(pf.fieldName);
          const valueFilter = valueFiltersByField.get(pf.fieldName);
          return {
            fieldName: pf.fieldName,
            ...(pf.subtotal && { subtotal: pf.subtotal }),
            ...(sort && { sort }),
            ...(pf.hiddenItems && { hiddenItems: pf.hiddenItems }),
            ...(pf.itemOrder?.length && !sort && { itemOrder: pf.itemOrder }),
            ...(pf.numberFormat && { numberFormat: pf.numberFormat }),
            ...(labelFilter && { labelFilter }),
            ...(valueFilter && { valueFilter }),
          };
        };

        let valuesInRows = false;
        let valuesRowPos: number | undefined;
        const rows: PivotAxisField[] = [];
        for (const f of childElements(firstChild(root, 'rowFields'), 'field')) {
          const idx = Number(attr(f, 'x'));
          if (idx === -2) { valuesInRows = true; valuesRowPos = rows.length; continue; }
          const pf = parsedFields[idx];
          if (!pf?.fieldName) continue;
          rows.push(buildAxisField(pf));
        }

        let valuesColPos: number | undefined;
        const columns: PivotAxisField[] = [];
        for (const f of childElements(firstChild(root, 'colFields'), 'field')) {
          const idx = Number(attr(f, 'x'));
          if (idx === -2) { valuesColPos = columns.length; continue; }
          if (idx < 0) continue;
          const pf = parsedFields[idx];
          if (!pf?.fieldName) continue;
          columns.push(buildAxisField(pf));
        }

        const filters: PivotFilterField[] = [];
        for (const pfEl of childElements(firstChild(root, 'pageFields'), 'pageField')) {
          const fld = Number(attr(pfEl, 'fld'));
          const pf = parsedFields[fld];
          if (!pf?.fieldName) continue;
          const itemAttr = attr(pfEl, 'item');
          let hiddenItems = pf.hiddenItems;
          if (itemAttr !== undefined && /^\d+$/u.test(itemAttr) && pf.sharedItems.length > 0) {
            const selected = pf.sharedItems[Number(itemAttr)];
            if (selected !== undefined) {
              hiddenItems = [...new Set(pf.sharedItems.filter(item => item !== selected))];
            }
          }
          filters.push({
            fieldName: pf.fieldName,
            ...(hiddenItems && hiddenItems.length > 0 && { hiddenItems }),
          });
        }

        const compactOff = attr(root, 'compact') === '0' || attr(root, 'compactData') === '0';
        const reportLayout: PivotReportLayout = compactOff
          ? (attr(root, 'outline') === '1' ? 'outline' : 'tabular')
          : 'compact';
        const subtotals: PivotSubtotalPosition = rows.some((_, idx) => {
          const fieldIdx = cacheFields.findIndex(cf => cf.name === rows[idx]!.fieldName);
          return fieldIdx >= 0 && parsedFields[fieldIdx]?.subtotalBottom;
        }) ? 'bottom' : 'top';
        const styleInfo = firstChild(root, 'pivotTableStyleInfo');
        const style = mapOoxmlPivotStyle(attr(styleInfo, 'name') ?? '', styles.customTableStyles, styles.customPivotStyles);
        const rawPivotName = attr(root, 'name')?.trim();
        const usedPivotNames = new Set((document.pivots ?? [])
          .filter(p => p.target.sheetId === sheetMeta.id)
          .map(p => ordinalNameKey(p.name)));
        const pivotName = rawPivotName && !usedPivotNames.has(ordinalNameKey(rawPivotName))
          ? rawPivotName
          : nextPivotName(document);
        const emptyCellText = attr(root, 'emptyCellText') ?? attr(root, 'missingCaption');
        const rowHeaderCaption = attr(root, 'rowHeaderCaption')?.trim();
        const colHeaderCaption = attr(root, 'colHeaderCaption')?.trim();
        const rawIndent = attr(root, 'indent');
        const compactIndent = rawIndent !== undefined && /^\d+$/u.test(rawIndent)
          ? Math.max(0, Math.min(127, Number(rawIndent)))
          : undefined;
        const rawPageWrap = attr(root, 'pageWrap');
        const filterFieldsPerColumn = rawPageWrap !== undefined && /^\d+$/u.test(rawPageWrap) && Number(rawPageWrap) > 0
          ? Number(rawPageWrap)
          : undefined;
        const errorCellText = attr(root, 'errorCaption');
        const altTextTitle = attr(root, 'altTextTitle')?.trim();
        const altTextDescription = attr(root, 'altTextDescription')?.trim();
        const refreshOnLoadAttr = attr(cacheRoot, 'refreshOnLoad');
        const valuesPosition = valuesInRows && valuesRowPos !== undefined && valuesRowPos < rows.length
          ? valuesRowPos
          : (!valuesInRows && valuesColPos !== undefined && valuesColPos < columns.length
            ? valuesColPos
            : undefined);

        const collapsedKeys: string[] = [];
        if (rows.length > 1) {
          const topRowPf = parsedFields.find(f => f.fieldName === rows[0]!.fieldName);
          if (topRowPf?.collapsedItems) collapsedKeys.push(...topRowPf.collapsedItems);
        }
        if (columns.length > 1) {
          const topColPf = parsedFields.find(f => f.fieldName === columns[0]!.fieldName);
          if (topColPf?.collapsedItems) collapsedKeys.push(...topColPf.collapsedItems);
        }

        const updatedVersionRaw = Number(attr(root, 'updatedVersion') ?? '0');
        const extLst = firstChild(root, 'extLst');
        let x14HideValuesRow = false;
        if (extLst) {
          for (const ext of childElements(extLst, 'ext')) {
            const x14Def = firstChild(ext, 'pivotTableDefinition');
            if (x14Def && attr(x14Def, 'hideValuesRow') === '1') {
              x14HideValuesRow = true;
              break;
            }
          }
        }
        const hideValuesRow = attr(root, 'hideValuesRow') === '1' || (updatedVersionRaw >= 4 && x14HideValuesRow);

        const pivotDoc: PivotTableDocument = {
          id: makeId(),
          name: pivotName,
          source,
          target: { sheetId: sheetMeta.id, row: targetRow, column: locArea.column },
          filters,
          columns,
          rows,
          values,
          ...(calculatedFields.length > 0 && { calculatedFields }),
          ...(fieldGroups.length > 0 && { fieldGroups }),
          ...(valuesInRows && { valuesInRows: true }),
          ...(valuesPosition !== undefined && { valuesPosition }),
          ...(rowHeaderCaption && { rowHeaderCaption }),
          ...(colHeaderCaption && { colHeaderCaption }),
          ...(collapsedKeys.length > 0 && { collapsedKeys: [...new Set(collapsedKeys)] }),
          reportLayout,
          subtotals,
          grandTotals: {
            rows: attr(root, 'colGrandTotals') !== '0',
            columns: attr(root, 'rowGrandTotals') !== '0',
          },
          showButtons: attr(root, 'showDrill') !== '0',
          showFieldHeaders: attr(root, 'showDropZones') !== '0' && attr(root, 'showHeaders') !== '0',
          ...(emptyCellText && { emptyCellText }),
          autoFitColumns: attr(root, 'useAutoFormatting') !== '0',
          ...(attr(root, 'preserveFormatting') === '0' && { preserveFormatting: false }),
          ...(attr(root, 'mergeItem') === '1' && { mergeLabels: true }),
          ...(compactIndent !== undefined && { compactIndent }),
          ...(attr(root, 'pageOverThenDown') === '1' && { filterLayout: 'overThenDown' as const }),
          ...(filterFieldsPerColumn !== undefined && { filterFieldsPerColumn }),
          ...(attr(root, 'showError') === '1' && { showErrorCells: true }),
          ...(errorCellText && { errorCellText }),
          ...(attr(root, 'showMissing') === '0' && { showEmptyCells: false }),
          ...(attr(root, 'useCustomLists') === '0' && { useCustomLists: false }),
          ...(attr(root, 'showDataTips') === '0' && { showTooltips: false }),
          ...(hideValuesRow && { hideValuesRow: true }),
          ...((attr(root, 'showEmptyRow') === '0' || attr(root, 'showEmptyCol') === '0') && { showEmptyLabels: false }),
          ...(attr(root, 'fieldListSortAscending') === '1' && { fieldListSort: 'alpha' as const }),
          ...(attr(root, 'printDrill') === '1' && { printExpandCollapseButtons: true }),
          ...(attr(root, 'itemPrintTitles') === '1' && { repeatRowLabelsOnPrint: true }),
          ...(attr(root, 'fieldPrintTitles') === '1' && { setPrintTitles: true }),
          ...(attr(root, 'enableDrill') === '0' && { enableShowDetails: false }),
          ...(refreshOnLoadAttr !== undefined && { refreshOnOpen: refreshOnLoadAttr === '1' || refreshOnLoadAttr === 'true' }),
          ...(altTextTitle && { altTextTitle }),
          ...(altTextDescription && { altTextDescription }),
          style,
          styleOptions: {
            rowHeaders: styleInfo ? attr(styleInfo, 'showRowHeaders') !== '0' : true,
            columnHeaders: styleInfo ? attr(styleInfo, 'showColHeaders') !== '0' : true,
            bandedRows: styleInfo ? isTruthyAttribute(styleInfo, 'showRowStripes') : false,
            bandedColumns: styleInfo ? isTruthyAttribute(styleInfo, 'showColStripes') : false,
          },
        };

        // Capture manual cell-level font overrides from static XLSX PivotTable cells before stripping them.
        const staticFontOverrides = new Map<number, CellStyle>();
        const targetSheet = document.sheets.find(sheet => sheet.id === sheetMeta.id);
        if (targetSheet) {
          for (const cell of targetSheet.cells) {
            if (
              cell.row < stripArea.row || cell.row >= stripArea.row + stripArea.rows ||
              cell.column < stripArea.column || cell.column >= stripArea.column + stripArea.columns
            ) {
              continue;
            }
            const st = cell.style;
            if (!st) continue;
            const fontOverride: {
              fontFamily?: string;
              fontSize?: number;
              italic?: boolean;
              underline?: boolean;
              strikethrough?: boolean;
            } = {};
            if (st.fontFamily !== undefined) fontOverride.fontFamily = st.fontFamily;
            if (st.fontSize !== undefined) fontOverride.fontSize = st.fontSize;
            if (st.italic !== undefined) fontOverride.italic = st.italic;
            if (st.underline !== undefined) fontOverride.underline = st.underline;
            if (st.strikethrough !== undefined) fontOverride.strikethrough = st.strikethrough;
            if (Object.keys(fontOverride).length > 0) {
              staticFontOverrides.set(cellKey({ row: cell.row, column: cell.column }), fontOverride);
            }
          }
        }
        let importedFormatOverrides: Record<string, CellStyle> | undefined;
        if (staticFontOverrides.size > 0) {
          try {
            const previewEval = evaluatePivotTable(document, pivotDoc);
            const map: Record<string, CellStyle> = {};
            for (const item of previewEval.cells) {
              if (!item.formatKey) continue;
              const fo = staticFontOverrides.get(cellKey({
                row: targetRow + item.rowOffset,
                column: locArea.column + item.colOffset,
              }));
              if (fo) map[item.formatKey] = fo;
            }
            if (Object.keys(map).length > 0) importedFormatOverrides = map;
          } catch {
            // Skip font overrides if pre-evaluation fails.
          }
        }
        const pivotToMaterialize: PivotTableDocument = importedFormatOverrides
          ? { ...pivotDoc, formatOverrides: importedFormatOverrides }
          : pivotDoc;

        // Strip static materialized cells and merges inside the XLSX PivotTable location so live materialization adopts clean cells.
        const strippedDoc: WorkbookDocument = {
          ...document,
          sheets: document.sheets.map(sheet => {
            if (sheet.id !== sheetMeta.id) return sheet;
            return {
              ...sheet,
              cells: sheet.cells.filter(cell =>
                cell.row < stripArea.row || cell.row >= stripArea.row + stripArea.rows ||
                cell.column < stripArea.column || cell.column >= stripArea.column + stripArea.columns,
              ),
              merges: sheet.merges.filter(merge => !overlaps(merge, stripArea)),
            };
          }),
        };
        document = materializePivotDocument(strippedDoc, pivotToMaterialize, makeId, { preserveColumnWidths: true });
        importedPivotParts.add(pivotPartKey);
      } catch {
        // Preserve static worksheet cells untouched if live PivotTable materialization fails; caller will report pivots omission.
      }
    }
  }
  const importedSlicers: SlicerDocument[] = [];
  const slicerCaches = new Map<string, {
    readonly sourceName: string;
    readonly pivotNames: readonly string[];
    readonly selectedItems: readonly string[];
    readonly useCustomLists?: boolean;
  }>();
  // Map pivotName -> cache field shared items for resolving slicer <i x=".." s="1"/>
  const pivotSharedItemsByName = new Map<string, ReadonlyMap<string, readonly string[]>>();
  for (const sheetMeta of sheetMetas) {
    const sheetRels = readRelationships(parts, sheetMeta.targetPath);
    for (const rel of sheetRels) {
      if (!rel.type.toLowerCase().endsWith('/pivottable')) continue;
      const ptBytes = parts.get(rel.target.toLowerCase());
      if (!ptBytes) continue;
      try {
        const ptRoot = parseXmlPart(ptBytes, `PivotTable ${rel.target}`).root;
        const ptName = attr(ptRoot, 'name')?.trim();
        if (!ptName) continue;
        const ptRels = readRelationships(parts, rel.target);
        const cacheRel = ptRels.find(r => r.type.toLowerCase().endsWith('/pivotcachedefinition'));
        if (!cacheRel) continue;
        const cacheBytes = parts.get(cacheRel.target.toLowerCase());
        if (!cacheBytes) continue;
        const cacheRoot = parseXmlPart(cacheBytes, `PivotCache ${cacheRel.target}`).root;
        const map = new Map<string, readonly string[]>();
        for (const cf of childElements(firstChild(cacheRoot, 'cacheFields'), 'cacheField')) {
          const cfName = (attr(cf, 'name') ?? '').trim();
          if (cfName) map.set(cfName.toLowerCase(), childElements(firstChild(cf, 'sharedItems')).map(sharedItemLabel));
        }
        pivotSharedItemsByName.set(ptName.toLowerCase(), map);
      } catch {
        // Ignore unparseable pivot cache during slicer lookup.
      }
    }
  }
  for (const [partKey, bytes] of parts) {
    if (!partKey.includes('slicercaches/') || !partKey.endsWith('.xml') || partKey.includes('_rels/')) continue;
    try {
      const scRoot = parseXmlPart(bytes, `SlicerCache ${partKey}`).root;
      const cacheName = attr(scRoot, 'name')?.trim();
      const sourceName = attr(scRoot, 'sourceName')?.trim();
      if (!cacheName || !sourceName) continue;
      const ptNames = childElements(firstChild(scRoot, 'pivotTables'), 'pivotTable')
        .map(el => attr(el, 'name')?.trim())
        .filter((n): n is string => Boolean(n));
      const sharedItems = ptNames.map(n => pivotSharedItemsByName.get(n.toLowerCase())?.get(sourceName.toLowerCase())).find(Boolean) ?? [];
      const dataEl = firstChild(scRoot, 'data');
      const tabularEl = firstChild(dataEl, 'tabular');
      const selected: string[] = [];
      for (const itemEl of childElements(firstChild(tabularEl, 'items'), 'i')) {
        if (isTruthyAttribute(itemEl, 's')) {
          const xText = attr(itemEl, 'x');
          const idx = xText !== undefined && /^\d+$/u.test(xText) ? Number(xText) : -1;
          const label = sharedItems[idx];
          if (label !== undefined) selected.push(label);
        }
      }
      const customListSort = attr(tabularEl, 'customListSort');
      slicerCaches.set(cacheName.toLowerCase(), {
        sourceName,
        pivotNames: ptNames,
        selectedItems: selected,
        ...(customListSort === '0' ? { useCustomLists: false } : {}),
      });
    } catch {
      // Ignore malformed slicer cache.
    }
  }
  const slicerDefsByName = new Map<string, {
    readonly name: string;
    readonly caption: string;
    readonly cacheName: string;
    readonly columns: number;
    readonly style: SlicerStyleId;
  }>();
  for (const [partKey, bytes] of parts) {
    if (!partKey.includes('slicers/') || !partKey.endsWith('.xml') || partKey.includes('_rels/')) continue;
    try {
      const sRoot = parseXmlPart(bytes, `Slicer ${partKey}`).root;
      for (const sEl of childElements(sRoot, 'slicer')) {
        const name = attr(sEl, 'name')?.trim();
        const cacheName = attr(sEl, 'cache')?.trim();
        if (!name || !cacheName) continue;
        const caption = attr(sEl, 'caption')?.trim() || name;
        const colsRaw = Number(attr(sEl, 'columnCount') ?? '1');
        const columns = Number.isFinite(colsRaw) ? Math.max(1, Math.min(8, Math.round(colsRaw))) : 1;
        const styleRaw = attr(sEl, 'styleName')?.trim() ?? '';
        const style: SlicerStyleId = isValidSlicerStyle(styleRaw) ? styleRaw : 'SlicerStyleLight1';
        slicerDefsByName.set(name.toLowerCase(), { name, caption, cacheName, columns, style });
      }
    } catch {
      // Ignore malformed slicer XML.
    }
  }
  if (slicerDefsByName.size > 0 && slicerCaches.size > 0) {
    for (const sheetMeta of sheetMetas) {
      const sheetRels = readRelationships(parts, sheetMeta.targetPath);
      for (const rel of sheetRels) {
        if (!rel.type.toLowerCase().endsWith('/drawing')) continue;
        const drwBytes = parts.get(rel.target.toLowerCase());
        if (!drwBytes) continue;
        try {
          const drwRoot = parseXmlPart(drwBytes, `Drawing ${rel.target}`).root;
          let anchorIndex = 0;
          for (const anchorEl of childElements(drwRoot)) {
            if (
              anchorEl.localName !== 'twoCellAnchor' &&
              anchorEl.localName !== 'oneCellAnchor' &&
              anchorEl.localName !== 'absoluteAnchor'
            ) {
              continue;
            }
            anchorIndex++;
            const cNvPrs = childElements(anchorEl, 'AlternateContent').flatMap(ac => {
              const choice = firstChild(ac, 'Choice');
              const gf = firstChild(choice, 'graphicFrame');
              const nv = firstChild(gf, 'nvGraphicFramePr');
              return nv ? childElements(nv, 'cNvPr') : [];
            });
            for (const cNvPr of cNvPrs) {
              const sName = attr(cNvPr, 'name')?.trim();
              if (!sName) continue;
              const def = slicerDefsByName.get(sName.toLowerCase());
              if (!def) continue;
              const cache = slicerCaches.get(def.cacheName.toLowerCase());
              if (!cache) continue;
              const fromEl = firstChild(anchorEl, 'from');
              const toEl = firstChild(anchorEl, 'to');
              const fromCol = Number(firstChild(fromEl, 'col')?.textContent ?? '0') + 1;
              const fromRow = Number(firstChild(fromEl, 'row')?.textContent ?? '0') + 1;
              const toCol = Number(firstChild(toEl, 'col')?.textContent ?? String(fromCol + 2)) + 1;
              const toRow = Number(firstChild(toEl, 'row')?.textContent ?? String(fromRow + 10)) + 1;
              const pivotIds = (document.pivots ?? [])
                .filter(p => cache.pivotNames.some(pn => pn.toLowerCase() === p.name.toLowerCase()))
                .map(p => p.id);
              const slicerDoc: SlicerDocument = {
                id: makeId(),
                name: nextSlicerName({ ...document, slicers: importedSlicers }, def.name),
                caption: def.caption,
                sheetId: sheetMeta.id,
                fieldName: cache.sourceName,
                pivotIds,
                anchor: {
                  row: Math.max(1, fromRow),
                  column: Math.max(1, fromCol),
                  offsetX: 0,
                  offsetY: 0,
                  width: Math.max(140, (toCol - fromCol) * 80),
                  height: Math.max(160, (toRow - fromRow) * 22),
                },
                zIndex: anchorIndex,
                columns: def.columns,
                style: def.style,
                ...(cache.useCustomLists === false && { useCustomLists: false }),
                ...(cache.selectedItems.length > 0 && { selectedItems: cache.selectedItems }),
              };
              importedSlicers.push(slicerDoc);
            }
          }
        } catch {
          // Ignore malformed drawing during slicer scan.
        }
      }
    }
  }
  if (importedSlicers.length > 0) {
    document = { ...document, slicers: importedSlicers };
    const affected = new Set(importedSlicers.flatMap(s => s.pivotIds));
    for (const pid of affected) {
      const latest = (document.pivots ?? []).find(p => p.id === pid);
      if (!latest) continue;
      try {
        document = materializePivotDocument(document, latest, makeId, { preserveColumnWidths: true });
      } catch {
        // Keep current cells if slicer re-materialization fails.
      }
    }
  }

  // Import Timelines (xl/timelineCaches + xl/timelines + drawing graphicFrames)
  const timelineCaches = new Map<string, ParsedTimelineCacheInfo>();
  for (const [partKey, bytes] of parts) {
    if (!partKey.includes('timelinecaches/') || !partKey.endsWith('.xml') || partKey.includes('_rels/')) continue;
    try {
      const tcRoot = parseXmlPart(bytes, `TimelineCache ${partKey}`).root;
      const cacheName = attr(tcRoot, 'name')?.trim();
      const sourceName = attr(tcRoot, 'sourceName')?.trim();
      if (!cacheName || !sourceName) continue;
      const ptNames = childElements(firstChild(tcRoot, 'pivotTables'), 'pivotTable')
        .map(el => attr(el, 'name')?.trim())
        .filter((n): n is string => Boolean(n));
      const stateEl = firstChild(tcRoot, 'state');
      const selEl = firstChild(stateEl, 'selection');
      const startDate = normalizeOoxmlTimelineDate(attr(selEl, 'startDate'), false);
      const endDate = normalizeOoxmlTimelineDate(attr(selEl, 'endDate'), false);
      timelineCaches.set(cacheName.toLowerCase(), {
        sourceName,
        pivotNames: ptNames,
        ...(startDate && endDate ? { startDate, endDate } : {}),
      });
    } catch {
      // Ignore malformed timeline cache.
    }
  }
  const timelineDefsByName = new Map<string, Element>();
  for (const [partKey, bytes] of parts) {
    if (!partKey.includes('timelines/') || !partKey.endsWith('.xml') || partKey.includes('_rels/')) continue;
    try {
      const tRoot = parseXmlPart(bytes, `Timeline ${partKey}`).root;
      const tEls = tRoot.localName === 'timeline' ? [tRoot] : childElements(tRoot, 'timeline');
      for (const tEl of tEls) {
        const name = attr(tEl, 'name')?.trim();
        if (name) timelineDefsByName.set(name.toLowerCase(), tEl);
      }
    } catch {
      // Ignore malformed timeline XML.
    }
  }
  const importedTimelines: TimelineDocument[] = [];
  if (timelineDefsByName.size > 0 && timelineCaches.size > 0) {
    const pivotByName = new Map<string, DocumentId>(
      (document.pivots ?? []).map(p => [p.name.toLowerCase(), p.id]),
    );
    const emuPerPx = 9525;
    for (const sheetMeta of sheetMetas) {
      const sheetRels = readRelationships(parts, sheetMeta.targetPath);
      for (const rel of sheetRels) {
        if (!rel.type.toLowerCase().endsWith('/drawing')) continue;
        const drwBytes = parts.get(rel.target.toLowerCase());
        if (!drwBytes) continue;
        try {
          const drwRoot = parseXmlPart(drwBytes, `Drawing ${rel.target}`).root;
          let anchorIndex = 0;
          for (const anchorEl of childElements(drwRoot)) {
            if (
              anchorEl.localName !== 'twoCellAnchor' &&
              anchorEl.localName !== 'oneCellAnchor' &&
              anchorEl.localName !== 'absoluteAnchor'
            ) {
              continue;
            }
            anchorIndex++;
            const directGf = firstChild(anchorEl, 'graphicFrame');
            const choiceGfs = childElements(anchorEl, 'AlternateContent').flatMap(ac => {
              const choice = firstChild(ac, 'Choice');
              const gf = firstChild(choice, 'graphicFrame');
              return gf ? [gf] : [];
            });
            const allGfs = directGf ? [directGf, ...choiceGfs] : choiceGfs;
            for (const gf of allGfs) {
              const nv = firstChild(gf, 'nvGraphicFramePr');
              const cNvPr = firstChild(nv, 'cNvPr');
              const tName = attr(cNvPr, 'name')?.trim();
              if (!tName) continue;
              const tEl = timelineDefsByName.get(tName.toLowerCase());
              if (!tEl) continue;
              const cacheName = attr(tEl, 'cache')?.trim();
              if (!cacheName) continue;
              const cache = timelineCaches.get(cacheName.toLowerCase());
              if (!cache) continue;
              const fromEl = firstChild(anchorEl, 'from');
              const extEl = firstChild(anchorEl, 'ext');
              const toEl = firstChild(anchorEl, 'to');
              const fromCol = Number(firstChild(fromEl, 'col')?.textContent ?? '0') + 1;
              const fromRow = Number(firstChild(fromEl, 'row')?.textContent ?? '0') + 1;
              const offsetX = Math.round(Number(firstChild(fromEl, 'colOff')?.textContent ?? '0') / emuPerPx);
              const offsetY = Math.round(Number(firstChild(fromEl, 'rowOff')?.textContent ?? '0') / emuPerPx);
              let width = 356;
              let height = 144;
              if (extEl) {
                const cx = Number(attr(extEl, 'cx') ?? '0');
                const cy = Number(attr(extEl, 'cy') ?? '0');
                if (cx > 0) width = Math.max(220, Math.round(cx / emuPerPx));
                if (cy > 0) height = Math.max(96, Math.round(cy / emuPerPx));
              } else if (toEl) {
                const toCol = Number(firstChild(toEl, 'col')?.textContent ?? String(fromCol + 3)) + 1;
                const toRow = Number(firstChild(toEl, 'row')?.textContent ?? String(fromRow + 5)) + 1;
                width = Math.max(220, (toCol - fromCol) * 96);
                height = Math.max(96, (toRow - fromRow) * 26);
              }
              importedTimelines.push(
                parseTimelineFromElements(
                  tEl,
                  cache,
                  sheetMeta.id,
                  pivotByName,
                  importedTimelines,
                  makeId,
                  { row: Math.max(1, fromRow), column: Math.max(1, fromCol), offsetX, offsetY, width, height },
                  anchorIndex,
                ),
              );
            }
          }
        } catch {
          // Ignore malformed drawing during timeline scan.
        }
      }
    }
  }
  if (importedTimelines.length > 0) {
    document = { ...document, timelines: importedTimelines };
    const affected = new Set(importedTimelines.flatMap(t => t.pivotIds));
    for (const pid of affected) {
      const latest = (document.pivots ?? []).find(p => p.id === pid);
      if (!latest) continue;
      try {
        document = materializePivotDocument(document, latest, makeId, { preserveColumnWidths: true });
      } catch {
        // Keep current cells if timeline re-materialization fails.
      }
    }
  }
  return { document, importedPivotParts };
}

function collectInternalCacheDefinedNames(parts: ReadonlyMap<string, Uint8Array>): ReadonlySet<string> {
  const names = new Set<string>();
  for (const [partKey, bytes] of parts) {
    if (!slicerCachePart.test(partKey) && !timelineCachePart.test(partKey)) continue;
    try {
      const root = parseXmlPart(bytes, `Cache ${partKey}`).root;
      const cacheName = attr(root, 'name')?.trim();
      if (cacheName) names.add(cacheName.toUpperCase());
    } catch {
      // Ignore malformed cache XML while collecting internal defined names.
    }
  }
  return names;
}

function importDefinedNames(
  workbookRoot: Element,
  sheetMetas: readonly ParsedSheetMeta[],
  tables: readonly WorkbookName[],
  makeId: IdFactory,
  report: XlsxReport,
  internalCacheNames: ReadonlySet<string> = new Set(),
): {
  readonly names: readonly WorkbookName[];
  readonly printBySheetId: ReadonlyMap<DocumentId, SheetDefinedPrint>;
  readonly chartDefinedNames: ReadonlyMap<string, string>;
} {
  const container = firstChild(workbookRoot, 'definedNames');
  const printBySheetId = new Map<DocumentId, SheetDefinedPrint>();
  const chartDefinedNames = new Map<string, string>();
  if (!container) return { names: [], printBySheetId, chartDefinedNames };
  const tableNames = new Set(tables.map(t => t.name.toUpperCase()));
  const seenKeys = new Set<string>();
  const sheetByName = new Map(sheetMetas.map(s => [ordinalNameKey(s.name), s]));
  const imported: WorkbookName[] = [];
  const omitted: string[] = [];
  const invalidControlPattern = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/u;

  for (const el of childElements(container, 'definedName')) {
    const rawName = (attr(el, 'name') ?? '').trim();
    const rawFormula = (textOf(el) ?? '').trim();
    const label = rawName ? `${rawName}=${rawFormula}` : rawFormula;
    const rawLocalId = attr(el, 'localSheetId');
    const upperName = rawName.toUpperCase();

    if (upperName === '_XLNM.PRINT_AREA' || upperName === '_XLNM.PRINT_TITLES') {
      const idx = rawLocalId !== undefined ? Number(rawLocalId) : -1;
      if (Number.isInteger(idx) && idx >= 0 && idx < sheetMetas.length) {
        const targetSheet = sheetMetas[idx]!;
        const formulaBody = rawFormula.startsWith('=') ? rawFormula.slice(1).trim() : rawFormula;
        const existing = printBySheetId.get(targetSheet.id);
        if (upperName === '_XLNM.PRINT_AREA') {
          const printArea = parsePrintAreaDefinedName(formulaBody, targetSheet.name, report);
          if (printArea) {
            printBySheetId.set(targetSheet.id, { ...existing, printArea });
          }
        } else {
          const printTitles = parsePrintTitlesDefinedName(formulaBody, targetSheet.name, report);
          if (printTitles) {
            printBySheetId.set(targetSheet.id, { ...existing, printTitles });
          }
        }
        continue;
      }
      if (label) omitted.push(label);
      continue;
    }

    if (upperName === '_XLNM._FILTERDATABASE') {
      continue;
    }

    if (rawLocalId === undefined && rawFormula === '#N/A' && internalCacheNames.has(upperName)) {
      continue;
    }

    if (rawLocalId === undefined && /^_XLCHART\./u.test(upperName)) {
      if (rawFormula) chartDefinedNames.set(rawName.toLowerCase(), rawFormula);
      continue;
    }

    if (!rawName || !isValidWorkbookIdentifier(rawName)) {
      if (label) omitted.push(label);
      continue;
    }

    let scopeSheetId: DocumentId | undefined;
    if (rawLocalId !== undefined) {
      const idx = Number(rawLocalId);
      if (!Number.isInteger(idx) || idx < 0 || idx >= sheetMetas.length) {
        omitted.push(label);
        continue;
      }
      scopeSheetId = sheetMetas[idx]!.id;
    }

    const formulaBody = rawFormula.startsWith('=') ? rawFormula.slice(1).trim() : rawFormula;
    const upper = rawName.toUpperCase();
    const scopedKey = `${scopeSheetId ?? ''}\0${upper}`;
    const rawComment = attr(el, 'comment')?.trim();
    const comment = rawComment && rawComment.length <= documentLimits.textLength && !invalidControlPattern.test(rawComment)
      ? rawComment
      : undefined;

    const split = splitLocationSheetAndRef(formulaBody);
    const targetSheet = split
      ? (split.sheetName !== undefined
        ? sheetByName.get(ordinalNameKey(split.sheetName))
        : scopeSheetId !== undefined
          ? sheetMetas.find(s => s.id === scopeSheetId)
          : undefined)
      : undefined;
    const extent = split && targetSheet ? parseCellReferenceOrRange(split.ref) : undefined;

    if (extent && targetSheet) {
      if (tableNames.has(upper) || seenKeys.has(scopedKey) || tables.length + imported.length >= documentLimits.names) {
        omitted.push(label);
        continue;
      }
      seenKeys.add(scopedKey);
      imported.push({
        id: makeId(),
        name: rawName,
        area: {
          sheetId: targetSheet.id,
          row: extent.row,
          column: extent.column,
          rows: extent.rows,
          columns: extent.columns,
        },
        isTable: false,
        ...(scopeSheetId !== undefined ? { scopeSheetId } : {}),
        ...(comment !== undefined ? { comment } : {}),
      });
      continue;
    }

    // Fallback: formula-based or spill-range defined name (e.g. `_xlfn.ANCHORARRAY(Lists!$B$5)`, `=OFFSET(...)`, `=LAMBDA(...)`, `=0.15`).
    const normalizedFormulaBody = stripXlfnPrefixes(normalizeAnchorArrayFormula(formulaBody));
    let formulaSource = normalizedFormulaBody.startsWith('=') ? normalizedFormulaBody : '=' + normalizedFormulaBody;
    let parsedNameFormula: ReturnType<typeof parseFormula> | undefined;
    if (
      normalizedFormulaBody.length > 0 &&
      formulaSource.length <= documentLimits.formulaLength &&
      !/\[[0-9]+\]/u.test(formulaSource)
    ) {
      try {
        parsedNameFormula = parseFormula(formulaSource);
      } catch {
        parsedNameFormula = undefined;
      }
      if (!parsedNameFormula && normalizedFormulaBody.includes(',')) {
        const body = normalizedFormulaBody.startsWith('=') ? normalizedFormulaBody.slice(1) : normalizedFormulaBody;
        const wrappedSource = `=(${body})`;
        if (wrappedSource.length <= documentLimits.formulaLength) {
          try {
            const wrapped = parseFormula(wrappedSource);
            if (wrapped.expression.kind === 'union') {
              parsedNameFormula = wrapped;
              formulaSource = wrappedSource;
            }
          } catch {
            // Leave parsedNameFormula undefined so it falls through to omitted.
          }
        }
      }
    }
    const has3dRef = parsedNameFormula !== undefined && parsedNameFormula.references.some(r => r.endSheet !== undefined);
    if (
      parsedNameFormula &&
      !has3dRef &&
      sheetMetas.length > 0 &&
      !tableNames.has(upper) &&
      !seenKeys.has(scopedKey) &&
      tables.length + imported.length < documentLimits.names
    ) {
      seenKeys.add(scopedKey);
      imported.push({
        id: makeId(),
        name: rawName,
        area: {
          sheetId: scopeSheetId ?? sheetMetas[0]!.id,
          row: 1,
          column: 1,
          rows: 1,
          columns: 1,
          invalid: true,
        },
        formula: formulaSource,
        isTable: false,
        ...(scopeSheetId !== undefined ? { scopeSheetId } : {}),
        ...(comment !== undefined ? { comment } : {}),
      });
      continue;
    }

    omitted.push(label);
  }

  if (omitted.length > 0) {
    report.add(
      exchangeCodes.definedNames,
      'Defined names were not imported: ' +
        omitted.slice(0, maxReportedNames).join(', ') +
        (omitted.length > maxReportedNames ? ` and ${omitted.length - maxReportedNames} more` : '') +
        '.',
    );
  }
  return { names: imported, printBySheetId, chartDefinedNames };
}

export async function importXlsx(
  file: Blob,
  options?: {
    readonly makeId?: IdFactory;
    readonly onProgress?: (stage: string, percent: number) => void;
  },
): Promise<XlsxImport> {
  const makeId = options?.makeId ?? (() => crypto.randomUUID());
  const onProgress = options?.onProgress;
  const yieldUi = () => new Promise<void>(resolve => setTimeout(resolve, 0));
  onProgress?.('Reading workbook archive…', 5);
  const report = new XlsxReport();
  const { parts, entries } = await readPackage(file);
  onProgress?.('Parsing theme, styles, and strings…', 18);
  if (onProgress) await yieldUi();
  scanEntries(entries, report);
  checkContentType(parts);
  const workbookBytes = parts.get('xl/workbook.xml');
  const relationshipBytes = parts.get('xl/_rels/workbook.xml.rels');
  if (!workbookBytes) {
    throw new PackageException('This file is not an XLSX workbook. No document was adopted.');
  }
  if (!relationshipBytes) throw new PackageException('XLSX relationships are missing. No document was adopted.');

  const workbook = parseXmlPart(workbookBytes, 'The XLSX workbook part');
  const relationships = parseXmlPart(relationshipBytes, 'The XLSX relationships part');
  const targets = new Map<string, string>();
  const targetTypes = new Map<string, string>();
  let sheetMetadataTarget: string | undefined;
  let themeTarget: string | undefined;
  for (const relationship of childElements(relationships.root, 'Relationship')) {
    const id = attr(relationship, 'Id');
    const target = attr(relationship, 'Target');
    if (!id || !target) continue;
    if (attr(relationship, 'TargetMode') === 'External') continue;
    const resolved = resolveTarget(target);
    const relType = attr(relationship, 'Type') ?? '';
    targets.set(id, resolved);
    targetTypes.set(id, relType);
    if (relType === sheetMetadataRelType) {
      sheetMetadataTarget = resolved;
    } else if (relType === themeRelType) {
      themeTarget = resolved;
    }
  }

  const use1904 = isTruthyAttribute(firstChild(workbook.root, 'workbookPr') ?? workbook.root, 'date1904');
  const calcPrEl = firstChild(workbook.root, 'calcPr');
  const rawCalcMode = calcPrEl ? attr(calcPrEl, 'calcMode')?.toLowerCase() : undefined;
  const calculationMode: WorkbookDocument['calculationMode'] =
    rawCalcMode === 'autonotable' ? 'automaticNoTable'
      : rawCalcMode === 'manual' ? 'manual'
        : calcPrEl ? 'automatic'
          : undefined;

  const sheetElements = childElements(firstChild(workbook.root, 'sheets'), 'sheet');
  if (sheetElements.length === 0) {
    throw new PackageException('XLSX has no worksheets. No document was adopted.');
  }
  if (sheetElements.length > documentLimits.sheets) {
    throw new PackageException(`The workbook has more than ${documentLimits.sheets} sheets. No document was adopted.`);
  }

  const themeBytes = parts.get((themeTarget ?? 'xl/theme/theme1.xml').toLowerCase());
  const themeColors = readThemeColors(themeBytes);
  const workbookTheme = readWorkbookTheme(themeBytes);
  const defaultShapeStyle = readDefaultShapeStyle(themeBytes, themeColors);
  const styles = readStyles(parts.get('xl/styles.xml'), report, themeColors, workbookTheme?.fonts);
  const shared = readSharedStrings(parts.get('xl/sharedstrings.xml'), report, themeColors, styles.indexedPalette);
  const sheetMetas: ParsedSheetMeta[] = [];
  for (const sheet of sheetElements) {
    const name = attr(sheet, 'name');
    const id = relationshipId(sheet);
    if (!name) throw new PackageException('XLSX sheet name is missing. No document was adopted.');
    const target = id ? targets.get(id) : undefined;
    if (!target) throw new PackageException(`XLSX worksheet relationship for ${name} is missing. No document was adopted.`);
    const relType = id ? targetTypes.get(id) ?? '' : '';
    const isChart = relType === chartsheetRelType || target.toLowerCase().startsWith('xl/chartsheets/');
    const isWorksheet = !relType || relType === worksheetRelType || target.toLowerCase().startsWith('xl/worksheets/');
    if (!isChart && !isWorksheet) {
      report.add(exchangeCodes.charts, `Sheet ${name} uses an unsupported sheet type and was skipped.`);
      continue;
    }
    const bytes = parts.get(target.toLowerCase());
    if (!bytes) throw new PackageException(`${isChart ? 'Chart sheet' : 'Worksheet'} part ${target} is missing. No document was adopted.`);
    const isHidden = attr(sheet, 'state') === 'hidden' || attr(sheet, 'state') === 'veryHidden';
    const parsed = parseXmlPart(bytes, `${isChart ? 'Chart sheet' : 'Worksheet'} ${name}`);
    sheetMetas.push({
      id: makeId(),
      name,
      kind: isChart ? 'chartsheet' : 'worksheet',
      ...(isHidden ? { hidden: true } : {}),
      targetPath: target,
      root: parsed.root,
      merges: isChart ? [] : readMerges(parsed.root),
      rels: readRelationships(parts, target),
    });
  }
  if (sheetMetas.length === 0) {
    throw new PackageException('XLSX has no supported worksheets or chart sheets. No document was adopted.');
  }

  const { tables, filterBySheetId, importedTableParts, tableDxfOverrides } = importTables(sheetMetas, parts, styles, report, makeId);
  const internalCacheNames = collectInternalCacheDefinedNames(parts);
  const { names: definedNames, printBySheetId, chartDefinedNames } = importDefinedNames(workbook.root, sheetMetas, tables, makeId, report, internalCacheNames);
  const allNames = [...tables, ...definedNames];

  const dynamicArrayCm = readDynamicArrayMetadata(parts.get((sheetMetadataTarget ?? 'xl/metadata.xml').toLowerCase()));
  const counters = { cells: 0, formulas: 0 };
  const mergeDxfDefaults = (cellStyle: CellStyle | undefined, dxf: CellStyle): CellStyle => {
    const base = cellStyle ?? {};
    const out: Record<string, unknown> = { ...base };
    for (const field of ['fillRgb', 'fillDetails', 'textRgb', 'bold', 'italic', 'underline', 'strikethrough', 'fontFamily', 'fontSize', 'alignment'] as const) {
      if (out[field] === undefined && dxf[field] !== undefined) {
        out[field] = dxf[field];
      }
    }
    return out as CellStyle;
  };
  const sheets: SheetDocument[] = [];
  const yieldStride = sheetMetas.length > 25 ? 2 : 1;
  for (let si = 0; si < sheetMetas.length; si++) {
    const meta = sheetMetas[si]!;
    if (onProgress) {
      const pct = 28 + Math.round((si / Math.max(1, sheetMetas.length)) * 44);
      onProgress(`Reading sheet ${si + 1} of ${sheetMetas.length} (${meta.name})…`, pct);
      if (si % yieldStride === 0) await yieldUi();
    }
    if (meta.kind === 'chartsheet') {
      const sheetPr = firstChild(meta.root, 'sheetPr');
      const tabColorEl = firstChild(sheetPr, 'tabColor');
      const resolvedTabColor = resolveOoxmlColor(tabColorEl, themeColors);
      const tabColor = resolvedTabColor !== 'default' && resolvedTabColor !== 'loss' ? resolvedTabColor.rgb : undefined;
      const protection = readSheetProtection(meta.root, report);
      const pageSetup = readSheetPageSetup(meta.root, report, printBySheetId.get(meta.id));
      sheets.push({
        ...emptyChartSheet(meta.id, meta.name),
        ...(meta.hidden ? { hidden: true } : {}),
        ...(tabColor !== undefined ? { tabColor } : {}),
        ...(protection !== undefined ? { protection } : {}),
        ...(pageSetup !== undefined ? { pageSetup } : {}),
      });
      continue;
    }
    const externalRels = readExternalHyperlinkRelationships(parts, meta.targetPath);
    const rawSheet = readWorksheet(meta.root, meta.id, meta.name, meta.merges, allNames, filterBySheetId.get(meta.id),
      dynamicArrayCm, shared, styles, themeColors, use1904, report, makeId, counters, externalRels,
      printBySheetId.get(meta.id));
    const sheetWithVisibility = meta.hidden ? { ...rawSheet, hidden: true } : rawSheet;
    const sheetTableDxfs = tableDxfOverrides.filter(o => o.sheetId === meta.id);
    const baseSheet = sheetTableDxfs.length === 0 ? sheetWithVisibility : {
      ...sheetWithVisibility,
      cells: rawSheet.cells.map(cell => {
        for (const ov of sheetTableDxfs) {
          const { row, column, rows, columns } = ov.area;
          if (cell.row < row || cell.row >= row + rows || cell.column < column || cell.column >= column + columns) continue;
          const isHeader = ov.headerRow && cell.row === row;
          const isTotal = ov.totalRow && cell.row === row + rows - 1;
          const dxf = isHeader ? ov.headerDxf : isTotal ? ov.totalsDxf : ov.dataDxf;
          if (!dxf) continue;
          return { ...cell, style: mergeDxfDefaults(cell.style, dxf) };
        }
        return cell;
      }),
    };
    const commentsRel = meta.rels.find(rel => rel.type === commentsRelType);
    const vmlRel = meta.rels.find(rel => rel.type === vmlDrawingRelType);
    const commentsBytes = commentsRel ? parts.get(commentsRel.target.toLowerCase()) : undefined;
    if (!commentsBytes) {
      sheets.push(baseSheet);
      continue;
    }
    const vmlBytes = vmlRel ? parts.get(vmlRel.target.toLowerCase()) : undefined;
    const comments = readSheetComments(commentsBytes, vmlBytes, baseSheet);
    sheets.push(comments.length > 0 ? { ...baseSheet, comments } : baseSheet);
  }

  const workbookProtection = readWorkbookProtection(workbook.root, report);
  const baseDocument: WorkbookDocument = {
    id: makeId(),
    formatVersion: 1,
    dateSystem: use1904 ? '1904' : '1900',
    sheets,
    names: allNames,
    ...(workbookTheme ? { theme: workbookTheme } : {}),
    ...(styles.customTableStyles?.length ? { customTableStyles: styles.customTableStyles } : {}),
    ...(styles.customPivotStyles?.length ? { customPivotStyles: styles.customPivotStyles } : {}),
    ...(workbookProtection ? { protection: workbookProtection } : {}),
    ...(calculationMode !== undefined ? { calculationMode } : {}),
  };

  onProgress?.('Importing PivotTables…', 76);
  if (onProgress) await yieldUi();
  const { document: withPivotsDoc, importedPivotParts } = importPivotTables(baseDocument, sheetMetas, parts, styles, makeId);
  onProgress?.('Importing charts and drawings…', 82);
  if (onProgress) await yieldUi();
  const {
    document: withChartsDoc,
    importedChartParts,
    importedDrawingParts: chartDrawingParts,
    hasUnsupportedCharts,
  } = importCharts(withPivotsDoc, sheetMetas, parts, makeId, chartDefinedNames);
  const wdpEntries = entries.filter(name => /^xl\/media\/.+\.(wdp|jxr|hdp)$/iu.test(name));
  let decodedWdpMedia: Map<string, Uint8Array> | undefined;
  if (wdpEntries.length > 0) {
    try {
      const { decodeJxrToPngBytes } = await import('../media/jxr-decoder');
      const map = new Map<string, Uint8Array>();
      for (const name of wdpEntries) {
        const key = name.toLowerCase();
        const raw = parts.get(key);
        if (!raw) continue;
        const png = await decodeJxrToPngBytes(raw);
        if (png) map.set(key, png);
      }
      if (map.size > 0) decodedWdpMedia = map;
    } catch {
      // Leave decodedWdpMedia undefined so unsupported-media reporting falls through cleanly.
    }
  }
  const {
    document: rawDocWithDrawings,
    importedDrawingParts: shapeDrawingParts,
    importedMediaParts,
    hasUnsupportedDrawings,
    graphicFrames,
  } = importDrawings(withChartsDoc, sheetMetas, parts, themeColors, makeId, decodedWdpMedia);
  let document = rawDocWithDrawings;
  if (graphicFrames.length > 0) {
    // Build slicer/timeline cache & definition lookups so grouped and top-level frames
    // all receive exact Excel row/col/offsetX/offsetY/width/height, zIndex, and groupId.
    const pivotByName = new Map<string, DocumentId>(
      (document.pivots ?? []).map(p => [p.name.toLowerCase(), p.id]),
    );
    const sharedItemsByCachePath = new Map<string, Map<string, string[]>>();
    const sharedItemsByX14CacheId = new Map<string, Map<string, string[]>>();
    for (const [partKey, bytes] of parts) {
      if (!pivotCacheDefPart.test(partKey) && !partKey.includes('pivotcachedefinition')) continue;
      if (!partKey.endsWith('.xml') || partKey.includes('_rels/')) continue;
      try {
        const pcRoot = parseXmlPart(bytes, `PivotCache ${partKey}`).root;
        const fieldsEl = firstChild(pcRoot, 'cacheFields');
        const map = new Map<string, string[]>();
        for (const cf of childElements(fieldsEl, 'cacheField')) {
          const fname = attr(cf, 'name')?.trim();
          if (!fname) continue;
          const shared = firstChild(cf, 'sharedItems');
          if (!shared) continue;
          const items: string[] = [];
          for (const it of childElements(shared)) {
            if (it.localName === 'd') {
              const raw = attr(it, 'v') ?? '';
              items.push(raw.length >= 10 ? raw.slice(0, 10) : raw);
            } else if (it.localName === 's' || it.localName === 'n' || it.localName === 'b') {
              items.push(attr(it, 'v') ?? '');
            } else if (it.localName === 'm') {
              items.push('(blank)');
            }
          }
          map.set(fname.toLowerCase(), items);
        }
        sharedItemsByCachePath.set(partKey.toLowerCase(), map);
        const extLst = firstChild(pcRoot, 'extLst');
        for (const ext of childElements(extLst, 'ext')) {
          for (const x14Def of childElements(ext, 'pivotCacheDefinition')) {
            const pcId = attr(x14Def, 'pivotCacheId')?.trim();
            if (pcId) sharedItemsByX14CacheId.set(pcId, map);
          }
        }
      } catch { /* ignore */ }
    }
    const pivotSharedItems = new Map<string, Map<string, string[]>>();
    for (const sheetMeta of sheetMetas) {
      const sheetRels = readRelationships(parts, sheetMeta.targetPath);
      for (const rel of sheetRels) {
        if (!rel.type.toLowerCase().endsWith('/pivottable')) continue;
        const ptBytes = parts.get(rel.target.toLowerCase());
        if (!ptBytes) continue;
        try {
          const ptRoot = parseXmlPart(ptBytes, `PivotTable ${rel.target}`).root;
          const ptName = attr(ptRoot, 'name')?.trim();
          if (!ptName) continue;
          const ptRels = readRelationships(parts, rel.target);
          const cacheRel = ptRels.find(r => r.type.toLowerCase().endsWith('/pivotcachedefinition'));
          if (!cacheRel) continue;
          const map = sharedItemsByCachePath.get(cacheRel.target.toLowerCase());
          if (map) pivotSharedItems.set(ptName.toLowerCase(), map);
        } catch { /* ignore */ }
      }
    }
    const scMap = new Map<string, { sourceName: string; pivotNames: string[]; selectedItems: string[]; useCustomLists?: boolean }>();
    for (const [partKey, bytes] of parts) {
      if (!partKey.includes('slicercaches/') || !partKey.endsWith('.xml') || partKey.includes('_rels/')) continue;
      try {
        const scRoot = parseXmlPart(bytes, `SlicerCache ${partKey}`).root;
        const cacheName = attr(scRoot, 'name')?.trim();
        const sourceName = attr(scRoot, 'sourceName')?.trim();
        if (!cacheName || !sourceName) continue;
        const ptNames = childElements(firstChild(scRoot, 'pivotTables'), 'pivotTable')
          .map(el => attr(el, 'name')?.trim())
          .filter((n): n is string => Boolean(n));
        const dataEl = firstChild(scRoot, 'data');
        const tabularEl = firstChild(dataEl, 'tabular');
        const tabularCacheId = attr(tabularEl, 'pivotCacheId')?.trim();
        const sharedItems =
          (tabularCacheId ? sharedItemsByX14CacheId.get(tabularCacheId)?.get(sourceName.toLowerCase()) : undefined) ??
          ptNames.map(n => pivotSharedItems.get(n.toLowerCase())?.get(sourceName.toLowerCase())).find(Boolean) ??
          [];
        const allItems = childElements(firstChild(tabularEl, 'items'), 'i');
        const selected: string[] = [];
        for (const itemEl of allItems) {
          if (isTruthyAttribute(itemEl, 's')) {
            const xText = attr(itemEl, 'x');
            const idx = xText !== undefined && /^\d+$/u.test(xText) ? Number(xText) : -1;
            const label = sharedItems[idx];
            if (label !== undefined) selected.push(label);
          }
        }
        // In Excel OOXML, all items marked s="1" means unfiltered.
        const isUnfiltered = allItems.length > 0 && selected.length === allItems.length;
        const customListSort = attr(tabularEl, 'customListSort');
        scMap.set(cacheName.toLowerCase(), {
          sourceName,
          pivotNames: ptNames,
          selectedItems: isUnfiltered ? [] : selected,
          ...(customListSort === '0' ? { useCustomLists: false } : {}),
        });
      } catch { /* ignore */ }
    }
    const sDefMap = new Map<string, { name: string; caption: string; cacheName: string; columns: number; style: SlicerStyleId }>();
    for (const [partKey, bytes] of parts) {
      if (!partKey.includes('slicers/') || !partKey.endsWith('.xml') || partKey.includes('_rels/')) continue;
      try {
        const sRoot = parseXmlPart(bytes, `Slicer ${partKey}`).root;
        for (const sEl of childElements(sRoot, 'slicer')) {
          const name = attr(sEl, 'name')?.trim();
          const cacheName = attr(sEl, 'cache')?.trim();
          if (!name || !cacheName) continue;
          const caption = attr(sEl, 'caption')?.trim() || name;
          const colsRaw = Number(attr(sEl, 'columnCount') ?? '1');
          const columns = Number.isFinite(colsRaw) ? Math.max(1, Math.min(8, Math.round(colsRaw))) : 1;
          const styleRaw = attr(sEl, 'styleName')?.trim() ?? '';
          const style: SlicerStyleId = isValidSlicerStyle(styleRaw) ? styleRaw : 'SlicerStyleLight1';
          sDefMap.set(name.toLowerCase(), { name, caption, cacheName, columns, style });
        }
      } catch { /* ignore */ }
    }
    const tcMap = new Map<string, ParsedTimelineCacheInfo>();
    for (const [partKey, bytes] of parts) {
      if (!partKey.includes('timelinecaches/') || !partKey.endsWith('.xml') || partKey.includes('_rels/')) continue;
      try {
        const tcRoot = parseXmlPart(bytes, `TimelineCache ${partKey}`).root;
        const cacheName = attr(tcRoot, 'name')?.trim();
        const sourceName = attr(tcRoot, 'sourceName')?.trim();
        if (!cacheName || !sourceName) continue;
        const ptNames = childElements(firstChild(tcRoot, 'pivotTables'), 'pivotTable')
          .map(el => attr(el, 'name')?.trim())
          .filter((n): n is string => Boolean(n));
        const stateEl = firstChild(tcRoot, 'state');
        const selEl = firstChild(stateEl, 'selection');
        const startDate = normalizeOoxmlTimelineDate(attr(selEl, 'startDate'), false);
        const endDate = normalizeOoxmlTimelineDate(attr(selEl, 'endDate'), false);
        tcMap.set(cacheName.toLowerCase(), {
          sourceName,
          pivotNames: ptNames,
          ...(startDate && endDate ? { startDate, endDate } : {}),
        });
      } catch { /* ignore */ }
    }
    const tDefMap = new Map<string, Element>();
    for (const [partKey, bytes] of parts) {
      if (!partKey.includes('timelines/') || !partKey.endsWith('.xml') || partKey.includes('_rels/')) continue;
      try {
        const tRoot = parseXmlPart(bytes, `Timeline ${partKey}`).root;
        const tEls = tRoot.localName === 'timeline' ? [tRoot] : childElements(tRoot, 'timeline');
        for (const tEl of tEls) {
          const name = attr(tEl, 'name')?.trim();
          if (name) tDefMap.set(name.toLowerCase(), tEl);
        }
      } catch { /* ignore */ }
    }

    const nextSlicers: SlicerDocument[] = [];
    const nextTimelines: TimelineDocument[] = [];
    const affectedPivotIds = new Set<DocumentId>();

    for (const frame of graphicFrames) {
      if (frame.kind === 'slicer') {
        const def = sDefMap.get(frame.name.toLowerCase());
        const cache = def ? scMap.get(def.cacheName.toLowerCase()) : undefined;
        if (!def || !cache) continue;
        const pivotIds = cache.pivotNames
          .map(n => pivotByName.get(n.toLowerCase()))
          .filter((id): id is DocumentId => id !== undefined);
        pivotIds.forEach(pid => affectedPivotIds.add(pid));
        nextSlicers.push({
          id: makeId(),
          name: nextSlicerName({ ...document, slicers: nextSlicers }, def.name),
          caption: def.caption,
          sheetId: frame.sheetId,
          fieldName: cache.sourceName,
          pivotIds,
          anchor: frame.anchor,
          zIndex: frame.zIndex,
          columns: def.columns,
          style: def.style,
          ...(cache.useCustomLists === false ? { useCustomLists: false } : {}),
          ...(cache.selectedItems.length > 0 ? { selectedItems: cache.selectedItems } : {}),
          ...(frame.groupId !== undefined ? { groupId: frame.groupId } : {}),
        });
      } else {
        const tEl = tDefMap.get(frame.name.toLowerCase());
        const cacheName = tEl ? attr(tEl, 'cache')?.trim() : undefined;
        const cache = cacheName ? tcMap.get(cacheName.toLowerCase()) : undefined;
        if (!tEl || !cache) continue;
        const tlDoc = parseTimelineFromElements(
          tEl,
          cache,
          frame.sheetId,
          pivotByName,
          nextTimelines,
          makeId,
          frame.anchor,
          frame.zIndex,
          frame.groupId,
        );
        tlDoc.pivotIds.forEach(pid => affectedPivotIds.add(pid));
        nextTimelines.push(tlDoc);
      }
    }

    if (nextSlicers.length > 0 || nextTimelines.length > 0) {
      document = {
        ...document,
        ...(nextSlicers.length > 0 ? { slicers: nextSlicers } : {}),
        ...(nextTimelines.length > 0 ? { timelines: nextTimelines } : {}),
      };
      for (const pid of affectedPivotIds) {
        const latest = (document.pivots ?? []).find(p => p.id === pid);
        if (!latest) continue;
        try {
          document = materializePivotDocument(document, latest, makeId, { preserveColumnWidths: true });
        } catch { /* keep cells */ }
      }
    }
  }
  const importedDrawingParts = new Set([...chartDrawingParts, ...shapeDrawingParts]);

  if (entries.some(name => tablePart.test(name) && !importedTableParts.has(name.toLowerCase()))) {
    report.add(exchangeCodes.tables, 'Tables were not imported.');
  }
  const hasUnimportedPivot = entries.some(name => pivotTablePart.test(name) && !importedPivotParts.has(name.toLowerCase()));
  const hasOrphanedCache = importedPivotParts.size === 0 && entries.some(name => /^(?:xl\/)?pivotcache\//iu.test(name));
  if (hasUnimportedPivot || hasOrphanedCache) {
    report.add(exchangeCodes.pivots,
      'PivotTable definitions (pivotTableDefinition/pivotCache) were not imported; materialized worksheet cell values and number formats remain.');
  }
  const chartDefPart = /^xl\/charts\/(?:chart|chartex)\d*\.xml$/iu;
  const hasUnimportedChart = entries.some(name =>
    chartDefPart.test(name) && !importedChartParts.has(name.toLowerCase()));
  if (hasUnsupportedCharts || hasUnimportedChart) {
    report.add(exchangeCodes.charts, 'Charts or chart sheets that could not be mapped cleanly to 2D charts were omitted.');
  }
  const hasUnimportedDrawing = entries.some(name => drawingPart.test(name) && !importedDrawingParts.has(name.toLowerCase()));
  const themeMediaParts = new Set<string>();
  for (const name of entries) {
    if (!themePart.test(name)) continue;
    for (const rel of readRelationships(parts, name)) {
      const target = rel.target.toLowerCase();
      if (target.startsWith('xl/media/')) themeMediaParts.add(target);
    }
  }
  const hasUnimportedMedia = entries.some(name => {
    const lower = name.toLowerCase();
    return lower.startsWith('xl/media/') && !importedMediaParts.has(lower) && !themeMediaParts.has(lower);
  });
  if (hasUnsupportedDrawings || hasUnimportedDrawing || hasUnimportedMedia) {
    report.add(exchangeCodes.drawings,
      'Unsupported drawing constructs (SmartArt, ActiveX, 3D/WordArt effects, or unsupported media formats) were omitted.');
  }

  try {
    validateWorkbook(document);
  } catch (error) {
    if (error instanceof DocumentError) {
      throw new PackageException(error.message + ' No document was adopted.');
    }
    throw error;
  }
  onProgress?.('Finalizing workbook…', 90);
  if (onProgress) await yieldUi();
  return {
    document: {
      ...document,
      defaultFontFamily: styles.defaultFontFamily ?? 'Calibri',
      defaultFontSize: styles.defaultFontSize ?? 11,
      ...(workbookTheme ? { theme: workbookTheme } : {}),
      ...(styles.customTableStyles?.length ? { customTableStyles: styles.customTableStyles } : {}),
      ...(styles.customPivotStyles?.length ? { customPivotStyles: styles.customPivotStyles } : {}),
      ...(styles.defaultTableStyle !== undefined ? { defaultTableStyle: styles.defaultTableStyle } : {}),
      ...(styles.defaultPivotStyle !== undefined ? { defaultPivotStyle: styles.defaultPivotStyle } : {}),
      ...(defaultShapeStyle ? { defaultShapeStyle } : {}),
      ...(styles.customCellStyles?.length ? { customCellStyles: styles.customCellStyles } : {}),
    },
    report,
  };
}
