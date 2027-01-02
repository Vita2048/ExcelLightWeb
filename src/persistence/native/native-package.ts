import { BlobReader, BlobWriter, TextReader, TextWriter, Uint8ArrayReader, ZipReader, ZipWriter } from '@zip.js/zip.js';
import type {
  AxisDimension, CellBorder, CellCache, CellDocument, CellExtent, CellFill, CellStyle,
  Coordinate, DocumentId, FigurePlacement, FilterClause, FilterComparisonOp, FilterCondition, FilterCriterion, FrozenPanes,
  PythonBinding, PythonBlock, PythonFigure, PythonTable, SheetDocument, SheetFilter, SheetSortState, SortLevel, SortOn,
  TableDesign, WorkbookDocument, WorkbookName,
} from '../../core/workbook';
import type {
  Chart3DView, ChartAxesConfig, ChartAxisConfig, ChartAxisDisplayUnits, ChartAxisLabelPosition,
  ChartBinMode, ChartDataLabelPosition, ChartDataLabelsConfig, ChartDocument, ChartElements,
  ChartErrorBars, ChartHiddenEmptyMode, ChartLegendConfig, ChartPlacement, ChartPlacementMode,
  ChartPointOverride, ChartQuartileMethod, ChartSeries, ChartShapeStyle, ChartSource,
  ChartTickMark, ChartTitleConfig, ChartTrendline, ChartType,
} from '../../core/chart';
import type { CellComment } from '../../core/comment';
import {
  cellRunStyleKeys,
  richTextLimits,
  type CellRunStyle,
  type CellTextRun,
} from '../../core/rich-text';
import {
  isValidInkEffect,
  isValidInkTool,
  type InkPoint,
  type InkStroke,
} from '../../core/ink';
import type {
  HeaderFooterSection,
  PageHeaderFooter,
  PageOrder,
  PageOrientation,
  PageScaleMode,
  PageSheetOptions,
  PaperSizeCode,
  PrintTitles,
  SheetPageSetup,
} from '../../core/page-setup';
import {
  decodeBase64Bytes, encodeBase64Bytes, extensionForMime, inspectMediaBytes, mediaLimits, isValidDrawingLineDash,
  isValidDrawing3dBevelPreset, isValidDrawing3dLightDirection, isValidDrawing3dLightRig, isValidDrawing3dMaterial,
  type ConnectorPoint, type Drawing3dBevel, type Drawing3dEffects, type DrawingBorderStyle, type DrawingFillStyle, type DrawingHyperlink, type DrawingLineDash, type DrawingLineSketch,
  type DrawingObject, type DrawingPlacement, type DrawingPlacementMode, type DrawingTextHorizontalAlign,
  type DrawingTextPadding, type DrawingTextRun, type DrawingTextStyle, type DrawingTextVerticalAlign, type MediaAsset,
  type MediaMimeType, type PictureAdjustments, type PictureCrop, type PictureEffects, type PictureGlowEffect,
  type ShapeCustomPoint, type ShapeCustomSubpath, type ShapeCustomVertex,
} from '../../core/drawing';
import type { ConnectorArrowHead, ConnectorRouting, ShapePreset } from '../../core/shape-geometry';
import { isValidHyperlinkTarget, type CellHyperlink } from '../../core/hyperlink';
import type {
  CellIsOperator, CfvoThreshold, CfvoType, ColorScaleStop, ConditionalFormatRule,
  DataBarAxisPosition, DataBarDirection, DataBarFillType, DateTimePeriod,
  IconSetName, IconSetThreshold, TextRuleOperator,
} from '../../core/conditional-format';
import type {
  DataValidationErrorStyle, DataValidationImeMode, DataValidationOperator,
  DataValidationRule, DataValidationType,
} from '../../core/data-validation';
import type {
  PivotAggregation, PivotAxisField, PivotFieldGroup, PivotFilterField, PivotGroupBy, PivotLabelFilter, PivotLabelFilterOp,
  PivotReportLayout, PivotShowValuesAs, PivotSortRule, PivotStyleId, PivotSubtotalPosition,
  PivotTableDocument, PivotValueField, PivotValueFilter, PivotValueFilterOp,
} from '../../core/pivot';
import {
  isCustomSlicerStyle,
  isValidSlicerStyle,
  slicerStyleElementKeys,
  type CustomSlicerStyle,
  type SlicerDocument,
  type SlicerElementFormat,
  type SlicerStyleElementKey,
  type SlicerStyleId,
} from '../../core/slicer';
import {
  isCustomTimelineStyle,
  isValidTimelineStyle,
  timelineLevels,
  timelineStyleElementKeys,
  type CustomTimelineStyle,
  type TimelineDocument,
  type TimelineElementFormat,
  type TimelineLevel,
  type TimelineStyleElementKey,
  type TimelineStyleId,
} from '../../core/timeline';
import {
  sparklineColorKeys,
  type SparklineAxisScaleType, type SparklineColors, type SparklineEmptyCellMode,
  type SparklineGroup, type SparklineItem, type SparklineType,
} from '../../core/sparkline';
import type { CustomCellStyle } from '../../core/cell-styles';
import { isValidPivotStyle } from '../../core/pivot-style';
import { isValidTableStyle, type CustomTableStyle, type TableStyleId } from '../../core/table-style';
import {
  isThemeColorSlot,
  isThemeEffectPreset,
  isThemeFontScheme,
  themeColorSlots,
  type ThemeColorRef,
  type ThemeFontScheme,
  type WorkbookTheme,
  type WorkbookThemeColors,
} from '../../core/theme';
import {
  protectionLimits,
  sheetPermissionKeys,
  type ProtectedRange,
  type ProtectionHashAlgorithm,
  type ProtectionPassword,
  type SheetProtection,
  type WorkbookProtection,
} from '../../core/protection';
import { DocumentError, documentLimits, formulaErrors, ownDto } from '../../core/workbook';
import { equalDto } from '../../core/workbook-delta';
import { migrateDetachedHeaders } from '../../core/workbook-names';
import { validateWorkbook } from '../../core/workbook-validation';
import { parseStrictJson } from './json-syntax';
import { PackageException } from './package-exception';
import { defaultPackageLimits, SaveFault, type PackageLimits, type SaveRequest } from './package-limits';
import { validateNativeFigurePayloads } from './png-validation';

const guidRegex = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;
const sheetEntryRegex = /^sheets\/[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\.json$/;
const mediaEntryRegex = /^media\/[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\.(png|jpg|jpeg|webp|svg)$/i;

function requireGuid(val: unknown, name: string): DocumentId {
  if (typeof val !== 'string' || !guidRegex.test(val) || val === '00000000-0000-0000-0000-000000000000') {
    throw new PackageException(`${name} must be a GUID.`);
  }
  return val.toLowerCase();
}

function requireObject(val: unknown, name: string): Record<string, unknown> {
  if (val === null || typeof val !== 'object' || Array.isArray(val)) {
    throw new PackageException(`${name} must be a JSON object.`);
  }
  return val as Record<string, unknown>;
}

function rejectUnknown(obj: Record<string, unknown>, ...allowed: string[]): Record<string, unknown> {
  const set = new Set(allowed);
  for (const key of Object.keys(obj)) {
    if (!set.has(key)) {
      throw new PackageException(`Unexpected property ${key}.`);
    }
  }
  return obj;
}

function requireProperty(obj: Record<string, unknown>, name: string): unknown {
  if (!Object.hasOwn(obj, name)) {
    throw new PackageException(`Missing property ${name}.`);
  }
  return obj[name];
}

function requireString(val: unknown, name: string): string {
  if (typeof val !== 'string') {
    throw new PackageException(`${name} must be a string.`);
  }
  return val;
}

function requireInt(val: unknown, name: string): number {
  if (typeof val !== 'number' || !Number.isInteger(val)) {
    throw new PackageException(`${name} must be an integer.`);
  }
  return val;
}

function requireBool(val: unknown, name: string): boolean {
  if (typeof val !== 'boolean') {
    throw new PackageException(`${name} must be a boolean.`);
  }
  return val;
}

function requireFinite(val: unknown, name: string): number {
  if (typeof val !== 'number' || !Number.isFinite(val)) {
    throw new PackageException(`${name} must be a finite number.`);
  }
  return val;
}

function readEntryText(bytes: Uint8Array): string {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    throw new PackageException('Malformed package JSON.');
  }
}

function firstDtoDifference(left: unknown, right: unknown, path = 'document'): string | undefined {
  if (Object.is(left, right)) return undefined;
  if (left === null || right === null || typeof left !== 'object' || typeof right !== 'object' ||
    Array.isArray(left) !== Array.isArray(right)) return path;
  const leftKeys = Object.keys(left);
  const rightKeys = Object.keys(right);
  if (leftKeys.length !== rightKeys.length) {
    const missingRight = leftKeys.find(key => !Object.hasOwn(right, key));
    if (missingRight) return `${path}.${missingRight} (missing after load)`;
    const missingLeft = rightKeys.find(key => !Object.hasOwn(left, key));
    if (missingLeft) return `${path}.${missingLeft} (added after load)`;
    return path;
  }
  for (const key of leftKeys) {
    if (!Object.hasOwn(right, key)) return `${path}.${key}`;
    const child = firstDtoDifference(
      (left as Record<string, unknown>)[key],
      (right as Record<string, unknown>)[key],
      Array.isArray(left) ? `${path}[${key}]` : `${path}.${key}`,
    );
    if (child) return child;
  }
  return undefined;
}

export async function loadNativePackage(blob: Blob, limits?: PackageLimits): Promise<WorkbookDocument> {
  const cfg = { ...defaultPackageLimits, ...limits };
  if (blob.size > cfg.maxPackageBytes) {
    throw new PackageException(`Package exceeds the ${cfg.maxPackageBytes} byte limit.`);
  }

  let manifestBytes: Uint8Array | undefined;
  let workbookBytes: Uint8Array | undefined;
  const sheetBytesMap = new Map<string, Uint8Array>();
  const mediaBytesMap = new Map<string, Uint8Array>();

  let reader: ZipReader<Blob>;
  try {
    reader = new ZipReader(new BlobReader(blob), {
      strictness: 'strict',
      checkCrc32: true,
      checkOverlappingEntry: true,
      useWebWorkers: false,
    });
  } catch {
    throw new PackageException('Package is not a valid .exlt archive.');
  }

  const seen = new Set<string>();
  let entryCount = 0;
  let expandedBytes = 0;

  try {
    for await (const entry of reader.getEntriesGenerator()) {
      entryCount++;
      if (entryCount > cfg.maxEntries) {
        throw new PackageException(`Package has more than ${cfg.maxEntries} entries.`);
      }

      const rawName = entry.filename;
      const name = rawName.replaceAll('\\', '/');

      if (name.includes('..') || name.startsWith('/') || name.includes(':') || name.endsWith('/') || entry.directory) {
        throw new PackageException(`Package entry path is not allowed: ${entry.filename}`);
      }

      const lowerName = name.toLowerCase();
      if (seen.has(name)) {
        throw new PackageException(`Duplicate package entry '${name}'.`);
      }
      seen.add(name);

      if (lowerName.startsWith('python/') || lowerName.startsWith('results/') || lowerName.startsWith('assets/')) {
        throw new PackageException('Executable metadata is not accepted in package version 1.');
      }

      if (name !== 'manifest.json' && name !== 'workbook.json' && !sheetEntryRegex.test(name) && !mediaEntryRegex.test(name)) {
        throw new PackageException(`Unexpected package entry '${name}'.`);
      }

      if (entry.uncompressedSize > cfg.maxEntryBytes) {
        throw new PackageException(`Package entry ${entry.filename} exceeds the entry limit.`);
      }

      let entryRead = 0;
      const chunks: Uint8Array[] = [];

      await entry.getData(
        new WritableStream<Uint8Array>({
          write(chunk) {
            entryRead += chunk.byteLength;
            expandedBytes += chunk.byteLength;
            if (entryRead > cfg.maxEntryBytes || expandedBytes > cfg.maxExpandedBytes) {
              throw new PackageException(`Package entry ${entry.filename} exceeds the size limit.`);
            }
            chunks.push(chunk);
          },
        }),
      );

      const merged = new Uint8Array(entryRead);
      let offset = 0;
      for (const ch of chunks) {
        merged.set(ch, offset);
        offset += ch.byteLength;
      }

      if (name === 'manifest.json') {
        manifestBytes = merged;
      } else if (name === 'workbook.json') {
        workbookBytes = merged;
      } else if (mediaEntryRegex.test(name)) {
        mediaBytesMap.set(lowerName, merged);
      } else {
        sheetBytesMap.set(lowerName, merged);
      }
    }
  } catch (err: unknown) {
    if (err instanceof PackageException) throw err;
    if (err && typeof err === 'object' && 'filename' in err && typeof (err as { filename: unknown }).filename === 'string') {
      throw new PackageException(`Package entry path is not allowed: ${(err as { filename: string }).filename}`);
    }
    if (err instanceof Error && err.message === 'Unsafe filename') {
      throw new PackageException('Package entry path is not allowed.');
    }
    throw new PackageException('Package is not a valid .exlt archive.');
  } finally {
    await reader.close().catch(() => {});
  }

  if (!manifestBytes || !workbookBytes) {
    throw new PackageException('Package manifest or workbook entry is missing.');
  }

  const document = readDocument(manifestBytes, workbookBytes, sheetBytesMap, mediaBytesMap);
  try {
    validateWorkbook(document);
    await validateNativeFigurePayloads(document);
  } catch (ex: unknown) {
    if (ex instanceof DocumentError) {
      throw new PackageException(ex.message);
    }
    throw ex;
  }
  return document;
}

function readDocument(
  manifestBytes: Uint8Array,
  workbookBytes: Uint8Array,
  sheetBytes: Map<string, Uint8Array>,
  mediaBytes: Map<string, Uint8Array>,
): WorkbookDocument {
  const manifest = parseStrictJson(readEntryText(manifestBytes));
  const workbook = parseStrictJson(readEntryText(workbookBytes));

  const manifestRoot = requireObject(manifest, 'manifest.json');
  rejectUnknown(manifestRoot, 'formatVersion', 'workbookId', 'dateSystem');

  const version = requireProperty(manifestRoot, 'formatVersion');
  if (typeof version !== 'number' || !Number.isInteger(version)) {
    throw new PackageException('formatVersion must be an integer.');
  }
  if (version !== 1) {
    throw new PackageException(`Unsupported package version ${version}. This build reads version 1.`);
  }

  const workbookId = requireGuid(requireProperty(manifestRoot, 'workbookId'), 'workbookId');
  const dateSystem = requireString(requireProperty(manifestRoot, 'dateSystem'), 'dateSystem');
  if (dateSystem !== '1900' && dateSystem !== '1904') {
    throw new PackageException(`Date system '${dateSystem}' is not supported. This prototype does not convert other epochs.`);
  }

  const workbookRoot = requireObject(workbook, 'workbook.json');
  rejectUnknown(workbookRoot, 'workbookId', 'sheets', 'names', 'pivots', 'slicers', 'timelines', 'charts', 'media', 'drawings', 'protection', 'theme', 'customTableStyles', 'customPivotStyles', 'customCellStyles', 'customSlicerStyles', 'customTimelineStyles', 'defaultTableStyle', 'defaultPivotStyle', 'defaultSlicerStyle', 'defaultTimelineStyle', 'defaultShapeStyle', 'defaultFontFamily', 'defaultFontSize', 'calculationMode');

  if (requireGuid(requireProperty(workbookRoot, 'workbookId'), 'workbookId') !== workbookId) {
    throw new PackageException('Workbook id does not match the manifest.');
  }

  const sheetList = requireProperty(workbookRoot, 'sheets');
  if (!Array.isArray(sheetList)) {
    throw new PackageException('sheets must be an array.');
  }

  const order: { id: DocumentId; name: string }[] = [];
  for (const item of sheetList) {
    const sheetObj = requireObject(item, 'sheet');
    rejectUnknown(sheetObj, 'id', 'name');
    order.push({
      id: requireGuid(requireProperty(sheetObj, 'id'), 'id'),
      name: requireString(requireProperty(sheetObj, 'name'), 'name'),
    });
  }

  if (order.length !== sheetBytes.size) {
    throw new PackageException('Sheet files do not match the workbook sheet list.');
  }

  const sheets: SheetDocument[] = [];
  for (const { id, name } of order) {
    const entryPath = `sheets/${id}.json`.toLowerCase();
    const bytes = sheetBytes.get(entryPath);
    if (!bytes) {
      throw new PackageException(`Sheet file sheets/${id}.json is missing.`);
    }
    sheets.push(readSheet(bytes, id, name));
  }

  let names: WorkbookName[] = [];
  if (Object.hasOwn(workbookRoot, 'names')) {
    const namesVal = workbookRoot.names;
    if (!Array.isArray(namesVal)) {
      throw new PackageException('Invalid workbook names: names must be an array.');
    }
    try {
      names = namesVal.map(readWorkbookName);
    } catch (ex) {
      if (ex instanceof PackageException) throw ex;
      throw new PackageException('Invalid workbook names: ' + (ex instanceof Error ? ex.message : String(ex)));
    }
  }

  let customSlicerStyles: CustomSlicerStyle[] | undefined;
  if (Object.hasOwn(workbookRoot, 'customSlicerStyles')) {
    const rawArr = workbookRoot.customSlicerStyles;
    if (!Array.isArray(rawArr)) {
      throw new PackageException('Invalid workbook customSlicerStyles: must be an array.');
    }
    const allowedEls = new Set<string>(slicerStyleElementKeys);
    customSlicerStyles = rawArr.map((raw, idx): CustomSlicerStyle => {
      const obj = requireObject(raw, `customSlicerStyles[${idx}]`);
      rejectUnknown(obj, 'id', 'name', 'elements');
      const id = requireString(requireProperty(obj, 'id'), `customSlicerStyles[${idx}].id`);
      if (!isCustomSlicerStyle(id)) throw new PackageException(`Invalid custom slicer style ID '${id}'.`);
      const name = requireString(requireProperty(obj, 'name'), `customSlicerStyles[${idx}].name`);
      const elsObj = requireObject(requireProperty(obj, 'elements'), `customSlicerStyles[${idx}].elements`);
      const elements: Partial<Record<SlicerStyleElementKey, SlicerElementFormat>> = {};
      for (const [k, v] of Object.entries(elsObj)) {
        if (!allowedEls.has(k)) throw new PackageException(`Invalid slicer style element '${k}'.`);
        const fObj = requireObject(v, `customSlicerStyles[${idx}].elements.${k}`);
        rejectUnknown(fObj, 'fillRgb', 'textRgb', 'bold', 'italic', 'underline', 'strikethrough', 'fontFamily', 'fontSize', 'borderRgb');
        elements[k as SlicerStyleElementKey] = {
          ...(Object.hasOwn(fObj, 'fillRgb') ? { fillRgb: requireString(fObj.fillRgb, `customSlicerStyles[${idx}].elements.${k}.fillRgb`) } : {}),
          ...(Object.hasOwn(fObj, 'textRgb') ? { textRgb: requireString(fObj.textRgb, `customSlicerStyles[${idx}].elements.${k}.textRgb`) } : {}),
          ...(Object.hasOwn(fObj, 'bold') ? { bold: requireBool(fObj.bold, `customSlicerStyles[${idx}].elements.${k}.bold`) } : {}),
          ...(Object.hasOwn(fObj, 'italic') ? { italic: requireBool(fObj.italic, `customSlicerStyles[${idx}].elements.${k}.italic`) } : {}),
          ...(Object.hasOwn(fObj, 'underline') ? { underline: requireBool(fObj.underline, `customSlicerStyles[${idx}].elements.${k}.underline`) } : {}),
          ...(Object.hasOwn(fObj, 'strikethrough') ? { strikethrough: requireBool(fObj.strikethrough, `customSlicerStyles[${idx}].elements.${k}.strikethrough`) } : {}),
          ...(Object.hasOwn(fObj, 'fontFamily') ? { fontFamily: requireString(fObj.fontFamily, `customSlicerStyles[${idx}].elements.${k}.fontFamily`) } : {}),
          ...(Object.hasOwn(fObj, 'fontSize') ? { fontSize: requireFinite(fObj.fontSize, `customSlicerStyles[${idx}].elements.${k}.fontSize`) } : {}),
          ...(Object.hasOwn(fObj, 'borderRgb') ? { borderRgb: requireString(fObj.borderRgb, `customSlicerStyles[${idx}].elements.${k}.borderRgb`) } : {}),
        };
      }
      return { id, name, elements };
    });
  }
  const defaultSlicerStyle = typeof workbookRoot.defaultSlicerStyle === 'string' &&
    isValidSlicerStyle(workbookRoot.defaultSlicerStyle, customSlicerStyles)
    ? (workbookRoot.defaultSlicerStyle as SlicerStyleId)
    : undefined;

  let slicers: SlicerDocument[] | undefined;
  if (Object.hasOwn(workbookRoot, 'slicers')) {
    const slicersVal = workbookRoot.slicers;
    if (!Array.isArray(slicersVal)) {
      throw new PackageException('Invalid workbook slicers: slicers must be an array.');
    }
    slicers = slicersVal.map((raw, idx): SlicerDocument => {
      const obj = requireObject(raw, `slicers[${idx}]`);
      rejectUnknown(obj, 'id', 'name', 'caption', 'sheetId', 'fieldName', 'pivotIds', 'anchor', 'columns', 'style', 'selectedItems', 'showHeader', 'sortOrder', 'useCustomLists', 'buttonHeight', 'zIndex', 'groupId', 'altText');
      const aObj = requireObject(requireProperty(obj, 'anchor'), `slicers[${idx}].anchor`);
      rejectUnknown(aObj, 'row', 'column', 'offsetX', 'offsetY', 'width', 'height');
      const style = requireString(requireProperty(obj, 'style'), `slicers[${idx}].style`);
      if (!isValidSlicerStyle(style, customSlicerStyles)) throw new PackageException(`Invalid slicer style '${style}'.`);
      const pivotIdsRaw = requireProperty(obj, 'pivotIds');
      if (!Array.isArray(pivotIdsRaw)) throw new PackageException(`Invalid slicers[${idx}].pivotIds.`);
      return {
        id: requireGuid(requireProperty(obj, 'id'), `slicers[${idx}].id`),
        name: requireString(requireProperty(obj, 'name'), `slicers[${idx}].name`),
        caption: requireString(requireProperty(obj, 'caption'), `slicers[${idx}].caption`),
        sheetId: requireGuid(requireProperty(obj, 'sheetId'), `slicers[${idx}].sheetId`),
        fieldName: requireString(requireProperty(obj, 'fieldName'), `slicers[${idx}].fieldName`),
        pivotIds: pivotIdsRaw.map((pid, pIdx) => requireGuid(pid, `slicers[${idx}].pivotIds[${pIdx}]`)),
        anchor: {
          row: requireInt(requireProperty(aObj, 'row'), `slicers[${idx}].anchor.row`),
          column: requireInt(requireProperty(aObj, 'column'), `slicers[${idx}].anchor.column`),
          ...(Object.hasOwn(aObj, 'offsetX') ? { offsetX: requireFinite(aObj.offsetX, `slicers[${idx}].anchor.offsetX`) } : {}),
          ...(Object.hasOwn(aObj, 'offsetY') ? { offsetY: requireFinite(aObj.offsetY, `slicers[${idx}].anchor.offsetY`) } : {}),
          width: requireFinite(requireProperty(aObj, 'width'), `slicers[${idx}].anchor.width`),
          height: requireFinite(requireProperty(aObj, 'height'), `slicers[${idx}].anchor.height`),
        },
        columns: requireInt(requireProperty(obj, 'columns'), `slicers[${idx}].columns`),
        style: style as SlicerStyleId,
        ...(Object.hasOwn(obj, 'selectedItems') ? { selectedItems: readPivotStringList(obj.selectedItems, `slicers[${idx}].selectedItems`) } : {}),
        ...(Object.hasOwn(obj, 'showHeader') ? { showHeader: requireBool(obj.showHeader, `slicers[${idx}].showHeader`) } : {}),
        ...(Object.hasOwn(obj, 'sortOrder') ? {
          sortOrder: (() => {
            const v = requireString(obj.sortOrder, `slicers[${idx}].sortOrder`);
            if (v !== 'asc' && v !== 'desc') throw new PackageException(`Invalid slicers[${idx}].sortOrder.`);
            return v;
          })(),
        } : {}),
        ...(Object.hasOwn(obj, 'useCustomLists') ? { useCustomLists: requireBool(obj.useCustomLists, `slicers[${idx}].useCustomLists`) } : {}),
    ...(Object.hasOwn(obj, 'buttonHeight') ? { buttonHeight: requireFinite(obj.buttonHeight, `slicers[${idx}].buttonHeight`) } : {}),
        ...(Object.hasOwn(obj, 'zIndex') ? { zIndex: requireInt(obj.zIndex, `slicers[${idx}].zIndex`) } : {}),
        ...(Object.hasOwn(obj, 'groupId') ? { groupId: requireGuid(obj.groupId, `slicers[${idx}].groupId`) } : {}),
        ...(Object.hasOwn(obj, 'altText') ? { altText: requireString(obj.altText, `slicers[${idx}].altText`) } : {}),
      };
    });
  }

  let customTimelineStyles: CustomTimelineStyle[] | undefined;
  if (Object.hasOwn(workbookRoot, 'customTimelineStyles')) {
    const rawArr = workbookRoot.customTimelineStyles;
    if (!Array.isArray(rawArr)) {
      throw new PackageException('Invalid workbook customTimelineStyles: must be an array.');
    }
    const allowedEls = new Set<string>(timelineStyleElementKeys);
    customTimelineStyles = rawArr.map((raw, idx): CustomTimelineStyle => {
      const obj = requireObject(raw, `customTimelineStyles[${idx}]`);
      rejectUnknown(obj, 'id', 'name', 'elements');
      const id = requireString(requireProperty(obj, 'id'), `customTimelineStyles[${idx}].id`);
      if (!isCustomTimelineStyle(id)) throw new PackageException(`Invalid custom timeline style ID '${id}'.`);
      const name = requireString(requireProperty(obj, 'name'), `customTimelineStyles[${idx}].name`);
      const elsObj = requireObject(requireProperty(obj, 'elements'), `customTimelineStyles[${idx}].elements`);
      const elements: Partial<Record<TimelineStyleElementKey, TimelineElementFormat>> = {};
      for (const [k, v] of Object.entries(elsObj)) {
        if (!allowedEls.has(k)) throw new PackageException(`Invalid timeline style element '${k}'.`);
        const fObj = requireObject(v, `customTimelineStyles[${idx}].elements.${k}`);
        rejectUnknown(fObj, 'fillRgb', 'textRgb', 'bold', 'italic', 'underline', 'strikethrough', 'fontFamily', 'fontSize', 'borderRgb');
        elements[k as TimelineStyleElementKey] = {
          ...(Object.hasOwn(fObj, 'fillRgb') ? { fillRgb: requireString(fObj.fillRgb, `customTimelineStyles[${idx}].elements.${k}.fillRgb`) } : {}),
          ...(Object.hasOwn(fObj, 'textRgb') ? { textRgb: requireString(fObj.textRgb, `customTimelineStyles[${idx}].elements.${k}.textRgb`) } : {}),
          ...(Object.hasOwn(fObj, 'bold') ? { bold: requireBool(fObj.bold, `customTimelineStyles[${idx}].elements.${k}.bold`) } : {}),
          ...(Object.hasOwn(fObj, 'italic') ? { italic: requireBool(fObj.italic, `customTimelineStyles[${idx}].elements.${k}.italic`) } : {}),
          ...(Object.hasOwn(fObj, 'underline') ? { underline: requireBool(fObj.underline, `customTimelineStyles[${idx}].elements.${k}.underline`) } : {}),
          ...(Object.hasOwn(fObj, 'strikethrough') ? { strikethrough: requireBool(fObj.strikethrough, `customTimelineStyles[${idx}].elements.${k}.strikethrough`) } : {}),
          ...(Object.hasOwn(fObj, 'fontFamily') ? { fontFamily: requireString(fObj.fontFamily, `customTimelineStyles[${idx}].elements.${k}.fontFamily`) } : {}),
          ...(Object.hasOwn(fObj, 'fontSize') ? { fontSize: requireFinite(fObj.fontSize, `customTimelineStyles[${idx}].elements.${k}.fontSize`) } : {}),
          ...(Object.hasOwn(fObj, 'borderRgb') ? { borderRgb: requireString(fObj.borderRgb, `customTimelineStyles[${idx}].elements.${k}.borderRgb`) } : {}),
        };
      }
      return { id, name, elements };
    });
  }
  const defaultTimelineStyle = typeof workbookRoot.defaultTimelineStyle === 'string' &&
    isValidTimelineStyle(workbookRoot.defaultTimelineStyle, customTimelineStyles)
    ? (workbookRoot.defaultTimelineStyle as TimelineStyleId)
    : undefined;

  let timelines: TimelineDocument[] | undefined;
  if (Object.hasOwn(workbookRoot, 'timelines')) {
    const timelinesVal = workbookRoot.timelines;
    if (!Array.isArray(timelinesVal)) {
      throw new PackageException('Invalid workbook timelines: timelines must be an array.');
    }
    const allowedLevels = new Set<string>(timelineLevels);
    timelines = timelinesVal.map((raw, idx): TimelineDocument => {
      const obj = requireObject(raw, `timelines[${idx}]`);
      rejectUnknown(
        obj,
        'id', 'name', 'caption', 'sheetId', 'fieldName', 'pivotIds', 'anchor', 'level',
        'startDate', 'endDate', 'style', 'showHeader', 'showSelectionLabel', 'showTimeLevel',
        'showScrollbar', 'zIndex', 'groupId', 'altText',
      );
      const aObj = requireObject(requireProperty(obj, 'anchor'), `timelines[${idx}].anchor`);
      rejectUnknown(aObj, 'row', 'column', 'offsetX', 'offsetY', 'width', 'height');
      const style = requireString(requireProperty(obj, 'style'), `timelines[${idx}].style`);
      if (!isValidTimelineStyle(style, customTimelineStyles)) throw new PackageException(`Invalid timeline style '${style}'.`);
      const level = requireString(requireProperty(obj, 'level'), `timelines[${idx}].level`);
      if (!allowedLevels.has(level)) throw new PackageException(`Invalid timeline level '${level}'.`);
      const pivotIdsRaw = requireProperty(obj, 'pivotIds');
      if (!Array.isArray(pivotIdsRaw)) throw new PackageException(`Invalid timelines[${idx}].pivotIds.`);
      return {
        id: requireGuid(requireProperty(obj, 'id'), `timelines[${idx}].id`),
        name: requireString(requireProperty(obj, 'name'), `timelines[${idx}].name`),
        caption: requireString(requireProperty(obj, 'caption'), `timelines[${idx}].caption`),
        sheetId: requireGuid(requireProperty(obj, 'sheetId'), `timelines[${idx}].sheetId`),
        fieldName: requireString(requireProperty(obj, 'fieldName'), `timelines[${idx}].fieldName`),
        pivotIds: pivotIdsRaw.map((pid, pIdx) => requireGuid(pid, `timelines[${idx}].pivotIds[${pIdx}]`)),
        anchor: {
          row: requireInt(requireProperty(aObj, 'row'), `timelines[${idx}].anchor.row`),
          column: requireInt(requireProperty(aObj, 'column'), `timelines[${idx}].anchor.column`),
          ...(Object.hasOwn(aObj, 'offsetX') ? { offsetX: requireFinite(aObj.offsetX, `timelines[${idx}].anchor.offsetX`) } : {}),
          ...(Object.hasOwn(aObj, 'offsetY') ? { offsetY: requireFinite(aObj.offsetY, `timelines[${idx}].anchor.offsetY`) } : {}),
          width: requireFinite(requireProperty(aObj, 'width'), `timelines[${idx}].anchor.width`),
          height: requireFinite(requireProperty(aObj, 'height'), `timelines[${idx}].anchor.height`),
        },
        level: level as TimelineLevel,
        ...(Object.hasOwn(obj, 'startDate') ? { startDate: requireString(obj.startDate, `timelines[${idx}].startDate`) } : {}),
        ...(Object.hasOwn(obj, 'endDate') ? { endDate: requireString(obj.endDate, `timelines[${idx}].endDate`) } : {}),
        style: style as TimelineStyleId,
        ...(Object.hasOwn(obj, 'showHeader') ? { showHeader: requireBool(obj.showHeader, `timelines[${idx}].showHeader`) } : {}),
        ...(Object.hasOwn(obj, 'showSelectionLabel') ? { showSelectionLabel: requireBool(obj.showSelectionLabel, `timelines[${idx}].showSelectionLabel`) } : {}),
        ...(Object.hasOwn(obj, 'showTimeLevel') ? { showTimeLevel: requireBool(obj.showTimeLevel, `timelines[${idx}].showTimeLevel`) } : {}),
        ...(Object.hasOwn(obj, 'showScrollbar') ? { showScrollbar: requireBool(obj.showScrollbar, `timelines[${idx}].showScrollbar`) } : {}),
        ...(Object.hasOwn(obj, 'zIndex') ? { zIndex: requireInt(obj.zIndex, `timelines[${idx}].zIndex`) } : {}),
        ...(Object.hasOwn(obj, 'groupId') ? { groupId: requireGuid(obj.groupId, `timelines[${idx}].groupId`) } : {}),
        ...(Object.hasOwn(obj, 'altText') ? { altText: requireString(obj.altText, `timelines[${idx}].altText`) } : {}),
      };
    });
  }

  let pivots: PivotTableDocument[] | undefined;
  if (Object.hasOwn(workbookRoot, 'pivots')) {
    const pivotsVal = workbookRoot.pivots;
    if (!Array.isArray(pivotsVal)) {
      throw new PackageException('Invalid workbook pivots: pivots must be an array.');
    }
    try {
      pivots = pivotsVal.map(readPivotTable);
    } catch (ex) {
      if (ex instanceof PackageException) throw ex;
      throw new PackageException('Invalid workbook pivots: ' + (ex instanceof Error ? ex.message : String(ex)));
    }
  }

  let charts: ChartDocument[] | undefined;
  if (Object.hasOwn(workbookRoot, 'charts')) {
    const chartsVal = workbookRoot.charts;
    if (!Array.isArray(chartsVal)) {
      throw new PackageException('Invalid workbook charts: charts must be an array.');
    }
    try {
      charts = chartsVal.map(readChartDocument);
    } catch (ex) {
      if (ex instanceof PackageException) throw ex;
      throw new PackageException('Invalid workbook charts: ' + (ex instanceof Error ? ex.message : String(ex)));
    }
  }

  let media: MediaAsset[] | undefined;
  if (Object.hasOwn(workbookRoot, 'media')) {
    const mediaVal = workbookRoot.media;
    if (!Array.isArray(mediaVal)) {
      throw new PackageException('Invalid workbook media: media must be an array.');
    }
    try {
      const seenPaths = new Set<string>();
      media = mediaVal.map(item => {
        const asset = readMediaAsset(item, mediaBytes, seenPaths);
        return asset;
      });
      if (seenPaths.size !== mediaBytes.size) {
        throw new PackageException('Media files do not match the workbook media list.');
      }
    } catch (ex) {
      if (ex instanceof PackageException) throw ex;
      throw new PackageException('Invalid workbook media: ' + (ex instanceof Error ? ex.message : String(ex)));
    }
  } else if (mediaBytes.size > 0) {
    throw new PackageException('Media files do not match the workbook media list.');
  }

  let drawings: DrawingObject[] | undefined;
  if (Object.hasOwn(workbookRoot, 'drawings')) {
    const drawingsVal = workbookRoot.drawings;
    if (!Array.isArray(drawingsVal)) {
      throw new PackageException('Invalid workbook drawings: drawings must be an array.');
    }
    try {
      drawings = drawingsVal.map(readDrawingObject);
    } catch (ex) {
      if (ex instanceof PackageException) throw ex;
      throw new PackageException('Invalid workbook drawings: ' + (ex instanceof Error ? ex.message : String(ex)));
    }
  }

  const protection = readWorkbookProtection(workbookRoot);
  const theme = readWorkbookThemePackage(workbookRoot);
  const customTableStyles = Array.isArray(workbookRoot.customTableStyles)
    ? (workbookRoot.customTableStyles as CustomTableStyle[])
    : undefined;
  const customPivotStyles = Array.isArray(workbookRoot.customPivotStyles)
    ? (workbookRoot.customPivotStyles as import('../../core/pivot-style').CustomPivotStyle[])
    : undefined;
  const customCellStyles = Array.isArray(workbookRoot.customCellStyles)
    ? (workbookRoot.customCellStyles as CustomCellStyle[])
    : undefined;
  const defaultTableStyle = typeof workbookRoot.defaultTableStyle === 'string' &&
    isValidTableStyle(workbookRoot.defaultTableStyle, customTableStyles)
    ? (workbookRoot.defaultTableStyle as TableStyleId)
    : undefined;
  const defaultPivotStyle = typeof workbookRoot.defaultPivotStyle === 'string' &&
    isValidPivotStyle(workbookRoot.defaultPivotStyle, customTableStyles, customPivotStyles)
    ? (workbookRoot.defaultPivotStyle as import('../../core/pivot-style').PivotStyleId)
    : undefined;
  const rawDefaultShape = workbookRoot.defaultShapeStyle;
  const defaultShapeStyle = rawDefaultShape && typeof rawDefaultShape === 'object' &&
    (rawDefaultShape as Record<string, unknown>).fill && typeof (rawDefaultShape as Record<string, unknown>).fill === 'object' &&
    (rawDefaultShape as Record<string, unknown>).outline && typeof (rawDefaultShape as Record<string, unknown>).outline === 'object' &&
    typeof (rawDefaultShape as Record<string, unknown>).textColorRgb === 'string' &&
    /^[0-9A-Fa-f]{6}$/u.test((rawDefaultShape as Record<string, unknown>).textColorRgb as string)
    ? (rawDefaultShape as import('../../core/drawing').DefaultShapeStyle)
    : undefined;
  const defaultFontFamily = typeof workbookRoot.defaultFontFamily === 'string' &&
    workbookRoot.defaultFontFamily.trim().length > 0 &&
    workbookRoot.defaultFontFamily.length <= 100 &&
    !/\p{Cc}/u.test(workbookRoot.defaultFontFamily)
    ? workbookRoot.defaultFontFamily.trim()
    : undefined;
  const defaultFontSize = typeof workbookRoot.defaultFontSize === 'number' &&
    Number.isFinite(workbookRoot.defaultFontSize) &&
    workbookRoot.defaultFontSize >= 6 &&
    workbookRoot.defaultFontSize <= 72
    ? workbookRoot.defaultFontSize
    : undefined;
  let calculationMode: WorkbookDocument['calculationMode'];
  if (Object.hasOwn(workbookRoot, 'calculationMode') && workbookRoot.calculationMode !== null && workbookRoot.calculationMode !== undefined) {
    const rawMode = requireString(workbookRoot.calculationMode, 'calculationMode');
    if (rawMode !== 'automatic' && rawMode !== 'automaticNoTable' && rawMode !== 'manual') {
      throw new PackageException(`Invalid calculationMode '${rawMode}'.`);
    }
    calculationMode = rawMode;
  }

  const doc: WorkbookDocument = {
    id: workbookId,
    formatVersion: 1,
    dateSystem: dateSystem as '1900' | '1904',
    sheets,
    names,
    ...(pivots && pivots.length > 0 ? { pivots } : {}),
    ...(slicers && slicers.length > 0 ? { slicers } : {}),
    ...(timelines && timelines.length > 0 ? { timelines } : {}),
    ...(charts && charts.length > 0 ? { charts } : {}),
    ...(media && media.length > 0 ? { media } : {}),
    ...(drawings && drawings.length > 0 ? { drawings } : {}),
    ...(protection !== undefined ? { protection } : {}),
    ...(theme !== undefined ? { theme } : {}),
    ...(customTableStyles && customTableStyles.length > 0 ? { customTableStyles } : {}),
    ...(customPivotStyles && customPivotStyles.length > 0 ? { customPivotStyles } : {}),
    ...(customCellStyles && customCellStyles.length > 0 ? { customCellStyles } : {}),
    ...(customSlicerStyles && customSlicerStyles.length > 0 ? { customSlicerStyles } : {}),
    ...(customTimelineStyles && customTimelineStyles.length > 0 ? { customTimelineStyles } : {}),
    ...(defaultTableStyle !== undefined ? { defaultTableStyle } : {}),
    ...(defaultPivotStyle !== undefined ? { defaultPivotStyle } : {}),
    ...(defaultSlicerStyle !== undefined ? { defaultSlicerStyle } : {}),
    ...(defaultTimelineStyle !== undefined ? { defaultTimelineStyle } : {}),
    ...(defaultShapeStyle !== undefined ? { defaultShapeStyle } : {}),
    ...(defaultFontFamily !== undefined ? { defaultFontFamily } : {}),
    ...(defaultFontSize !== undefined ? { defaultFontSize } : {}),
    ...(calculationMode !== undefined ? { calculationMode } : {}),
  };

  return migrateDetachedHeaders(doc);
}

function readWorkbookName(raw: unknown): WorkbookName {
  const obj = requireObject(raw, 'name');
  rejectUnknown(obj, 'Id', 'Name', 'Area', 'Formula', 'Comment', 'IsTable', 'Design', 'HeaderLabels', 'ScopeSheetId');

  const id = requireGuid(requireProperty(obj, 'Id'), 'Id');
  const name = requireString(requireProperty(obj, 'Name'), 'Name');
  const areaObj = requireObject(requireProperty(obj, 'Area'), 'Area');
  rejectUnknown(areaObj, 'SheetId', 'Row', 'Column', 'Rows', 'Columns', 'IsInvalid');

  const sheetId = requireGuid(requireProperty(areaObj, 'SheetId'), 'SheetId');
  const row = requireInt(requireProperty(areaObj, 'Row'), 'Row');
  const column = requireInt(requireProperty(areaObj, 'Column'), 'Column');
  const rows = requireInt(requireProperty(areaObj, 'Rows'), 'Rows');
  const columns = requireInt(requireProperty(areaObj, 'Columns'), 'Columns');
  const isInvalid = Object.hasOwn(areaObj, 'IsInvalid') ? requireBool(areaObj.IsInvalid, 'IsInvalid') : false;

  let design: TableDesign | undefined;
  if (Object.hasOwn(obj, 'Design') && obj.Design !== null) {
    const dObj = requireObject(obj.Design, 'Design');
    rejectUnknown(dObj, 'Style', 'HeaderRow', 'TotalRow', 'FirstColumn', 'LastColumn', 'BandedRows', 'BandedColumns', 'FilterButton');
    const styleStr = requireString(requireProperty(dObj, 'Style'), 'Style');
    if (!isValidTableStyle(styleStr)) {
      throw new PackageException('Invalid table design style.');
    }
    design = {
      style: styleStr as TableDesign['style'],
      headerRow: requireBool(requireProperty(dObj, 'HeaderRow'), 'HeaderRow'),
      totalRow: requireBool(requireProperty(dObj, 'TotalRow'), 'TotalRow'),
      firstColumn: Object.hasOwn(dObj, 'FirstColumn') ? requireBool(dObj.FirstColumn, 'FirstColumn') : false,
      lastColumn: Object.hasOwn(dObj, 'LastColumn') ? requireBool(dObj.LastColumn, 'LastColumn') : false,
      bandedRows: Object.hasOwn(dObj, 'BandedRows') ? requireBool(dObj.BandedRows, 'BandedRows') : true,
      bandedColumns: Object.hasOwn(dObj, 'BandedColumns') ? requireBool(dObj.BandedColumns, 'BandedColumns') : false,
      filterButton: Object.hasOwn(dObj, 'FilterButton') ? requireBool(dObj.FilterButton, 'FilterButton') : true,
    };
  }

  let headerLabels: string[] | undefined;
  if (Object.hasOwn(obj, 'HeaderLabels') && obj.HeaderLabels !== null) {
    if (!Array.isArray(obj.HeaderLabels)) {
      throw new PackageException('HeaderLabels must be an array.');
    }
    headerLabels = obj.HeaderLabels.map((lbl, idx) => requireString(lbl, `HeaderLabels[${idx}]`));
  }

  const formula = Object.hasOwn(obj, 'Formula') && obj.Formula !== null ? requireString(obj.Formula, 'Formula') : undefined;
  const comment = Object.hasOwn(obj, 'Comment') && obj.Comment !== null ? requireString(obj.Comment, 'Comment') : undefined;
  const scopeSheetId = Object.hasOwn(obj, 'ScopeSheetId') && obj.ScopeSheetId !== null
    ? requireGuid(obj.ScopeSheetId, 'ScopeSheetId')
    : undefined;

  return {
    id,
    name,
    area: { sheetId, row, column, rows, columns, ...(isInvalid ? { invalid: true } : {}) },
    ...(formula !== undefined ? { formula } : {}),
    ...(scopeSheetId !== undefined ? { scopeSheetId } : {}),
    ...(comment !== undefined ? { comment } : {}),
    isTable: Object.hasOwn(obj, 'IsTable') ? requireBool(obj.IsTable, 'IsTable') : false,
    ...(design ? { design } : {}),
    ...(headerLabels ? { headerLabels } : {}),
  };
}

function readPivotStringList(raw: unknown, prop: string): readonly string[] {
  if (!Array.isArray(raw)) throw new PackageException(`${prop} must be an array.`);
  return raw.map((item, idx) => requireString(item, `${prop}[${idx}]`));
}

function readPivotAxisField(raw: unknown): PivotAxisField {
  const obj = requireObject(raw, 'axisField');
  rejectUnknown(obj, 'fieldName', 'subtotal', 'sort', 'hiddenItems', 'itemOrder', 'numberFormat', 'labelFilter', 'valueFilter');
  const fieldName = requireString(requireProperty(obj, 'fieldName'), 'fieldName');
  let subtotal: PivotAxisField['subtotal'];
  if (Object.hasOwn(obj, 'subtotal')) {
    const val = requireString(obj.subtotal, 'subtotal');
    if (val !== 'automatic' && val !== 'none') throw new PackageException('Invalid axis subtotal.');
    subtotal = val;
  }
  let sort: PivotSortRule | undefined;
  if (Object.hasOwn(obj, 'sort')) {
    const sObj = requireObject(obj.sort, 'sort');
    rejectUnknown(sObj, 'direction', 'byValueFieldId', 'byScope');
    const dir = requireString(requireProperty(sObj, 'direction'), 'direction');
    if (dir !== 'asc' && dir !== 'desc') throw new PackageException('Invalid pivot sort direction.');
    let byScope: PivotSortRule['byScope'];
    if (Object.hasOwn(sObj, 'byScope')) {
      const rawScope = sObj.byScope;
      if (!Array.isArray(rawScope)) throw new PackageException('Invalid pivot sort byScope.');
      byScope = rawScope.map(item => {
        const eObj = requireObject(item, 'byScope entry');
        rejectUnknown(eObj, 'fieldName', 'itemLabel');
        return {
          fieldName: requireString(requireProperty(eObj, 'fieldName'), 'fieldName'),
          itemLabel: requireString(requireProperty(eObj, 'itemLabel'), 'itemLabel'),
        };
      });
    }
    sort = {
      direction: dir,
      ...(Object.hasOwn(sObj, 'byValueFieldId') ? { byValueFieldId: requireGuid(sObj.byValueFieldId, 'byValueFieldId') } : {}),
      ...(byScope && byScope.length > 0 ? { byScope } : {}),
    };
  }
  let labelFilter: PivotLabelFilter | undefined;
  if (Object.hasOwn(obj, 'labelFilter')) {
    const lfObj = requireObject(obj.labelFilter, 'labelFilter');
    rejectUnknown(lfObj, 'op', 'value', 'value2');
    const op = requireString(requireProperty(lfObj, 'op'), 'labelFilter.op') as PivotLabelFilterOp;
    labelFilter = {
      op,
      value: requireString(requireProperty(lfObj, 'value'), 'labelFilter.value'),
      ...(Object.hasOwn(lfObj, 'value2') ? { value2: requireString(lfObj.value2, 'labelFilter.value2') } : {}),
    };
  }
  let valueFilter: PivotValueFilter | undefined;
  if (Object.hasOwn(obj, 'valueFilter')) {
    const vfObj = requireObject(obj.valueFilter, 'valueFilter');
    const kind = requireString(requireProperty(vfObj, 'kind'), 'valueFilter.kind');
    if (kind === 'comparison') {
      rejectUnknown(vfObj, 'kind', 'op', 'valueFieldId', 'value', 'value2');
      valueFilter = {
        kind: 'comparison',
        op: requireString(requireProperty(vfObj, 'op'), 'valueFilter.op') as PivotValueFilterOp,
        valueFieldId: requireGuid(requireProperty(vfObj, 'valueFieldId'), 'valueFilter.valueFieldId'),
        value: requireFinite(requireProperty(vfObj, 'value'), 'valueFilter.value'),
        ...(Object.hasOwn(vfObj, 'value2') ? { value2: requireFinite(vfObj.value2, 'valueFilter.value2') } : {}),
      };
    } else if (kind === 'topN') {
      rejectUnknown(vfObj, 'kind', 'direction', 'count', 'mode', 'valueFieldId');
      const direction = requireString(requireProperty(vfObj, 'direction'), 'valueFilter.direction');
      const mode = requireString(requireProperty(vfObj, 'mode'), 'valueFilter.mode');
      if (direction !== 'top' && direction !== 'bottom') throw new PackageException('Invalid topN direction.');
      if (mode !== 'items' && mode !== 'percent' && mode !== 'sum') throw new PackageException('Invalid topN mode.');
      valueFilter = {
        kind: 'topN',
        direction,
        count: requireFinite(requireProperty(vfObj, 'count'), 'valueFilter.count'),
        mode,
        valueFieldId: requireGuid(requireProperty(vfObj, 'valueFieldId'), 'valueFilter.valueFieldId'),
      };
    } else {
      throw new PackageException(`Invalid valueFilter kind '${kind}'.`);
    }
  }
  return {
    fieldName,
    ...(subtotal !== undefined ? { subtotal } : {}),
    ...(sort !== undefined ? { sort } : {}),
    ...(Object.hasOwn(obj, 'hiddenItems') ? { hiddenItems: readPivotStringList(obj.hiddenItems, 'hiddenItems') } : {}),
    ...(Object.hasOwn(obj, 'itemOrder') ? { itemOrder: readPivotStringList(obj.itemOrder, 'itemOrder') } : {}),
    ...(Object.hasOwn(obj, 'numberFormat') ? { numberFormat: requireString(obj.numberFormat, 'numberFormat') } : {}),
    ...(labelFilter !== undefined ? { labelFilter } : {}),
    ...(valueFilter !== undefined ? { valueFilter } : {}),
  };
}

function readPivotValueField(raw: unknown): PivotValueField {
  const obj = requireObject(raw, 'valueField');
  rejectUnknown(obj, 'id', 'fieldName', 'customName', 'aggregation', 'showValuesAs', 'baseField', 'baseItem', 'numberFormat');
  return {
    id: requireGuid(requireProperty(obj, 'id'), 'id'),
    fieldName: requireString(requireProperty(obj, 'fieldName'), 'fieldName'),
    ...(Object.hasOwn(obj, 'customName') ? { customName: requireString(obj.customName, 'customName') } : {}),
    aggregation: requireString(requireProperty(obj, 'aggregation'), 'aggregation') as PivotAggregation,
    ...(Object.hasOwn(obj, 'showValuesAs') ? { showValuesAs: requireString(obj.showValuesAs, 'showValuesAs') as PivotShowValuesAs } : {}),
    ...(Object.hasOwn(obj, 'baseField') ? { baseField: requireString(obj.baseField, 'baseField') } : {}),
    ...(Object.hasOwn(obj, 'baseItem') ? { baseItem: requireString(obj.baseItem, 'baseItem') } : {}),
    ...(Object.hasOwn(obj, 'numberFormat') ? { numberFormat: requireString(obj.numberFormat, 'numberFormat') } : {}),
  };
}

function readPivotFilterField(raw: unknown): PivotFilterField {
  const obj = requireObject(raw, 'filterField');
  rejectUnknown(obj, 'fieldName', 'hiddenItems', 'multiSelect');
  return {
    fieldName: requireString(requireProperty(obj, 'fieldName'), 'fieldName'),
    ...(Object.hasOwn(obj, 'hiddenItems') ? { hiddenItems: readPivotStringList(obj.hiddenItems, 'hiddenItems') } : {}),
    ...(Object.hasOwn(obj, 'multiSelect') ? { multiSelect: requireBool(obj.multiSelect, 'multiSelect') } : {}),
  };
}

function readPivotExtent(raw: unknown, prop: string): CellExtent {
  const obj = requireObject(raw, prop);
  rejectUnknown(obj, 'row', 'column', 'rows', 'columns');
  return {
    row: requireInt(requireProperty(obj, 'row'), `${prop}.row`),
    column: requireInt(requireProperty(obj, 'column'), `${prop}.column`),
    rows: requireInt(requireProperty(obj, 'rows'), `${prop}.rows`),
    columns: requireInt(requireProperty(obj, 'columns'), `${prop}.columns`),
  };
}

function readPivotTable(raw: unknown): PivotTableDocument {
  const obj = requireObject(raw, 'pivot');
  rejectUnknown(
    obj,
    'id', 'name', 'source', 'target', 'extent', 'filters', 'columns', 'rows', 'values',
    'valuesInRows', 'valuesPosition', 'rowHeaderCaption', 'colHeaderCaption',
    'calculatedFields', 'fieldGroups',
    'reportLayout', 'subtotals', 'grandTotals', 'repeatLabels', 'blankRows',
    'showButtons', 'showFieldHeaders', 'emptyCellText', 'autoFitColumns',
    'preserveFormatting', 'formatOverrides',
    'mergeLabels', 'ownedMerges', 'compactIndent', 'filterLayout', 'filterFieldsPerColumn',
    'showErrorCells', 'errorCellText', 'showEmptyCells', 'useCustomLists',
    'showTooltips', 'hideValuesRow', 'showEmptyLabels', 'fieldListSort',
    'printExpandCollapseButtons', 'repeatRowLabelsOnPrint', 'setPrintTitles',
    'enableShowDetails', 'refreshOnOpen', 'altTextTitle', 'altTextDescription',
    'style', 'styleOptions', 'collapsedKeys',
  );
  const srcObj = requireObject(requireProperty(obj, 'source'), 'source');
  const srcKind = requireString(requireProperty(srcObj, 'kind'), 'source.kind');
  let source: PivotTableDocument['source'];
  if (srcKind === 'range') {
    rejectUnknown(srcObj, 'kind', 'area');
    const aObj = requireObject(requireProperty(srcObj, 'area'), 'source.area');
    rejectUnknown(aObj, 'sheetId', 'row', 'column', 'rows', 'columns', 'invalid');
    source = {
      kind: 'range',
      area: {
        sheetId: requireGuid(requireProperty(aObj, 'sheetId'), 'source.area.sheetId'),
        row: requireInt(requireProperty(aObj, 'row'), 'source.area.row'),
        column: requireInt(requireProperty(aObj, 'column'), 'source.area.column'),
        rows: requireInt(requireProperty(aObj, 'rows'), 'source.area.rows'),
        columns: requireInt(requireProperty(aObj, 'columns'), 'source.area.columns'),
        ...(Object.hasOwn(aObj, 'invalid') ? { invalid: requireBool(aObj.invalid, 'source.area.invalid') } : {}),
      },
    };
  } else if (srcKind === 'table') {
    rejectUnknown(srcObj, 'kind', 'tableId');
    source = { kind: 'table', tableId: requireGuid(requireProperty(srcObj, 'tableId'), 'source.tableId') };
  } else if (srcKind === 'consolidation') {
    rejectUnknown(srcObj, 'kind', 'rangeSets', 'pageFieldNames');
    const rsArr = requireProperty(srcObj, 'rangeSets');
    if (!Array.isArray(rsArr) || rsArr.length === 0) {
      throw new PackageException('Invalid pivot consolidation source.rangeSets.');
    }
    const rangeSets = rsArr.map((rawRs, idx) => {
      const rsObj = requireObject(rawRs, `source.rangeSets[${idx}]`);
      rejectUnknown(rsObj, 'area', 'pageItems');
      const aObj = requireObject(requireProperty(rsObj, 'area'), `source.rangeSets[${idx}].area`);
      rejectUnknown(aObj, 'sheetId', 'row', 'column', 'rows', 'columns', 'invalid');
      return {
        area: {
          sheetId: requireGuid(requireProperty(aObj, 'sheetId'), `source.rangeSets[${idx}].area.sheetId`),
          row: requireInt(requireProperty(aObj, 'row'), `source.rangeSets[${idx}].area.row`),
          column: requireInt(requireProperty(aObj, 'column'), `source.rangeSets[${idx}].area.column`),
          rows: requireInt(requireProperty(aObj, 'rows'), `source.rangeSets[${idx}].area.rows`),
          columns: requireInt(requireProperty(aObj, 'columns'), `source.rangeSets[${idx}].area.columns`),
          ...(Object.hasOwn(aObj, 'invalid') ? { invalid: requireBool(aObj.invalid, `source.rangeSets[${idx}].area.invalid`) } : {}),
        },
        ...(Object.hasOwn(rsObj, 'pageItems') ? { pageItems: readPivotStringList(rsObj.pageItems, `source.rangeSets[${idx}].pageItems`) } : {}),
      };
    });
    const pageFieldNames = Object.hasOwn(srcObj, 'pageFieldNames')
      ? readPivotStringList(srcObj.pageFieldNames, 'source.pageFieldNames')
      : undefined;
    source = {
      kind: 'consolidation',
      rangeSets,
      ...(pageFieldNames ? { pageFieldNames } : {}),
    };
  } else {
    throw new PackageException(`Invalid pivot source kind '${srcKind}'.`);
  }

  const targetObj = requireObject(requireProperty(obj, 'target'), 'target');
  rejectUnknown(targetObj, 'sheetId', 'row', 'column');
  const gtObj = requireObject(requireProperty(obj, 'grandTotals'), 'grandTotals');
  rejectUnknown(gtObj, 'rows', 'columns');
  const soObj = requireObject(requireProperty(obj, 'styleOptions'), 'styleOptions');
  rejectUnknown(soObj, 'rowHeaders', 'columnHeaders', 'bandedRows', 'bandedColumns');

  const filtersRaw = requireProperty(obj, 'filters');
  const colsRaw = requireProperty(obj, 'columns');
  const rowsRaw = requireProperty(obj, 'rows');
  const valuesRaw = requireProperty(obj, 'values');
  if (!Array.isArray(filtersRaw) || !Array.isArray(colsRaw) || !Array.isArray(rowsRaw) || !Array.isArray(valuesRaw)) {
    throw new PackageException('PivotTable filters, columns, rows, and values must be arrays.');
  }

  return {
    id: requireGuid(requireProperty(obj, 'id'), 'id'),
    name: requireString(requireProperty(obj, 'name'), 'name'),
    source,
    target: {
      sheetId: requireGuid(requireProperty(targetObj, 'sheetId'), 'target.sheetId'),
      row: requireInt(requireProperty(targetObj, 'row'), 'target.row'),
      column: requireInt(requireProperty(targetObj, 'column'), 'target.column'),
    },
    ...(Object.hasOwn(obj, 'extent') ? { extent: readPivotExtent(obj.extent, 'extent') } : {}),
    filters: filtersRaw.map(readPivotFilterField),
    columns: colsRaw.map(readPivotAxisField),
    rows: rowsRaw.map(readPivotAxisField),
    values: valuesRaw.map(readPivotValueField),
    ...(Object.hasOwn(obj, 'calculatedFields') ? {
      calculatedFields: (() => {
        const cfRaw = obj.calculatedFields;
        if (!Array.isArray(cfRaw)) throw new PackageException('PivotTable calculatedFields must be an array.');
        return cfRaw.map((entry, idx) => {
          const cObj = requireObject(entry, `calculatedFields[${idx}]`);
          rejectUnknown(cObj, 'name', 'formula');
          return {
            name: requireString(requireProperty(cObj, 'name'), `calculatedFields[${idx}].name`),
            formula: requireString(requireProperty(cObj, 'formula'), `calculatedFields[${idx}].formula`),
          };
        });
      })(),
    } : {}),
    ...(Object.hasOwn(obj, 'fieldGroups') ? {
      fieldGroups: (() => {
        const fgRaw = obj.fieldGroups;
        if (!Array.isArray(fgRaw)) throw new PackageException('PivotTable fieldGroups must be an array.');
        const validGroupBy = new Set<PivotGroupBy>(['years', 'quarters', 'months', 'days', 'hours', 'minutes', 'seconds', 'range']);
        return fgRaw.map((entry, idx): PivotFieldGroup => {
          const gObj = requireObject(entry, `fieldGroups[${idx}]`);
          rejectUnknown(gObj, 'name', 'baseField', 'groupBy', 'start', 'end', 'step');
          const groupBy = requireString(requireProperty(gObj, 'groupBy'), `fieldGroups[${idx}].groupBy`) as PivotGroupBy;
          if (!validGroupBy.has(groupBy)) throw new PackageException(`Invalid fieldGroups[${idx}].groupBy '${groupBy}'.`);
          return {
            name: requireString(requireProperty(gObj, 'name'), `fieldGroups[${idx}].name`),
            baseField: requireString(requireProperty(gObj, 'baseField'), `fieldGroups[${idx}].baseField`),
            groupBy,
            ...(Object.hasOwn(gObj, 'start') ? { start: requireFinite(gObj.start, `fieldGroups[${idx}].start`) } : {}),
            ...(Object.hasOwn(gObj, 'end') ? { end: requireFinite(gObj.end, `fieldGroups[${idx}].end`) } : {}),
            ...(Object.hasOwn(gObj, 'step') ? { step: requireFinite(gObj.step, `fieldGroups[${idx}].step`) } : {}),
          };
        });
      })(),
    } : {}),
    ...(Object.hasOwn(obj, 'valuesInRows') ? { valuesInRows: requireBool(obj.valuesInRows, 'valuesInRows') } : {}),
    ...(Object.hasOwn(obj, 'valuesPosition') ? {
      valuesPosition: (() => {
        const pos = requireInt(obj.valuesPosition, 'valuesPosition');
        if (pos < 0) throw new PackageException('Invalid pivot valuesPosition.');
        return pos;
      })(),
    } : {}),
    ...(Object.hasOwn(obj, 'rowHeaderCaption') ? { rowHeaderCaption: requireString(obj.rowHeaderCaption, 'rowHeaderCaption') } : {}),
    ...(Object.hasOwn(obj, 'colHeaderCaption') ? { colHeaderCaption: requireString(obj.colHeaderCaption, 'colHeaderCaption') } : {}),
    reportLayout: requireString(requireProperty(obj, 'reportLayout'), 'reportLayout') as PivotReportLayout,
    subtotals: requireString(requireProperty(obj, 'subtotals'), 'subtotals') as PivotSubtotalPosition,
    grandTotals: {
      rows: requireBool(requireProperty(gtObj, 'rows'), 'grandTotals.rows'),
      columns: requireBool(requireProperty(gtObj, 'columns'), 'grandTotals.columns'),
    },
    ...(Object.hasOwn(obj, 'repeatLabels') ? { repeatLabels: requireBool(obj.repeatLabels, 'repeatLabels') } : {}),
    ...(Object.hasOwn(obj, 'blankRows') ? { blankRows: requireBool(obj.blankRows, 'blankRows') } : {}),
    ...(Object.hasOwn(obj, 'showButtons') ? { showButtons: requireBool(obj.showButtons, 'showButtons') } : {}),
    ...(Object.hasOwn(obj, 'showFieldHeaders') ? { showFieldHeaders: requireBool(obj.showFieldHeaders, 'showFieldHeaders') } : {}),
    ...(Object.hasOwn(obj, 'emptyCellText') ? { emptyCellText: requireString(obj.emptyCellText, 'emptyCellText') } : {}),
    ...(Object.hasOwn(obj, 'autoFitColumns') ? { autoFitColumns: requireBool(obj.autoFitColumns, 'autoFitColumns') } : {}),
    ...(Object.hasOwn(obj, 'preserveFormatting') ? { preserveFormatting: requireBool(obj.preserveFormatting, 'preserveFormatting') } : {}),
    ...(Object.hasOwn(obj, 'formatOverrides') ? {
      formatOverrides: (() => {
        const foObj = requireObject(obj.formatOverrides, 'formatOverrides');
        const out: Record<string, CellStyle> = {};
        for (const [k, rawStyle] of Object.entries(foObj)) {
          const parsed = readStyle(requireObject(rawStyle, `formatOverrides.${k}`), false);
          if (parsed) out[k] = parsed;
        }
        return out;
      })(),
    } : {}),
    ...(Object.hasOwn(obj, 'mergeLabels') ? { mergeLabels: requireBool(obj.mergeLabels, 'mergeLabels') } : {}),
    ...(Object.hasOwn(obj, 'ownedMerges') ? {
      ownedMerges: (() => {
        if (!Array.isArray(obj.ownedMerges)) throw new PackageException('Invalid pivot ownedMerges.');
        return obj.ownedMerges.map((item, idx) => readPivotExtent(item, `ownedMerges[${idx}]`));
      })(),
    } : {}),
    ...(Object.hasOwn(obj, 'compactIndent') ? {
      compactIndent: (() => {
        const indent = requireInt(obj.compactIndent, 'compactIndent');
        if (indent < 0 || indent > 127) throw new PackageException('Invalid pivot compactIndent.');
        return indent;
      })(),
    } : {}),
    ...(Object.hasOwn(obj, 'filterLayout') ? {
      filterLayout: (() => {
        const val = requireString(obj.filterLayout, 'filterLayout');
        if (val !== 'downThenOver' && val !== 'overThenDown') throw new PackageException('Invalid pivot filterLayout.');
        return val;
      })(),
    } : {}),
    ...(Object.hasOwn(obj, 'filterFieldsPerColumn') ? {
      filterFieldsPerColumn: (() => {
        const wrap = requireInt(obj.filterFieldsPerColumn, 'filterFieldsPerColumn');
        if (wrap < 0) throw new PackageException('Invalid pivot filterFieldsPerColumn.');
        return wrap;
      })(),
    } : {}),
    ...(Object.hasOwn(obj, 'showErrorCells') ? { showErrorCells: requireBool(obj.showErrorCells, 'showErrorCells') } : {}),
    ...(Object.hasOwn(obj, 'errorCellText') ? { errorCellText: requireString(obj.errorCellText, 'errorCellText') } : {}),
    ...(Object.hasOwn(obj, 'showEmptyCells') ? { showEmptyCells: requireBool(obj.showEmptyCells, 'showEmptyCells') } : {}),
    ...(Object.hasOwn(obj, 'useCustomLists') ? { useCustomLists: requireBool(obj.useCustomLists, 'useCustomLists') } : {}),
    ...(Object.hasOwn(obj, 'showTooltips') ? { showTooltips: requireBool(obj.showTooltips, 'showTooltips') } : {}),
    ...(Object.hasOwn(obj, 'hideValuesRow') ? { hideValuesRow: requireBool(obj.hideValuesRow, 'hideValuesRow') } : {}),
    ...(Object.hasOwn(obj, 'showEmptyLabels') ? { showEmptyLabels: requireBool(obj.showEmptyLabels, 'showEmptyLabels') } : {}),
    ...(Object.hasOwn(obj, 'fieldListSort') ? {
      fieldListSort: (() => {
        const val = requireString(obj.fieldListSort, 'fieldListSort');
        if (val !== 'source' && val !== 'alpha') throw new PackageException('Invalid pivot fieldListSort.');
        return val;
      })(),
    } : {}),
    ...(Object.hasOwn(obj, 'printExpandCollapseButtons') ? { printExpandCollapseButtons: requireBool(obj.printExpandCollapseButtons, 'printExpandCollapseButtons') } : {}),
    ...(Object.hasOwn(obj, 'repeatRowLabelsOnPrint') ? { repeatRowLabelsOnPrint: requireBool(obj.repeatRowLabelsOnPrint, 'repeatRowLabelsOnPrint') } : {}),
    ...(Object.hasOwn(obj, 'setPrintTitles') ? { setPrintTitles: requireBool(obj.setPrintTitles, 'setPrintTitles') } : {}),
    ...(Object.hasOwn(obj, 'enableShowDetails') ? { enableShowDetails: requireBool(obj.enableShowDetails, 'enableShowDetails') } : {}),
    ...(Object.hasOwn(obj, 'refreshOnOpen') ? { refreshOnOpen: requireBool(obj.refreshOnOpen, 'refreshOnOpen') } : {}),
    ...(Object.hasOwn(obj, 'altTextTitle') ? { altTextTitle: requireString(obj.altTextTitle, 'altTextTitle') } : {}),
    ...(Object.hasOwn(obj, 'altTextDescription') ? { altTextDescription: requireString(obj.altTextDescription, 'altTextDescription') } : {}),
    style: requireString(requireProperty(obj, 'style'), 'style') as PivotStyleId,
    styleOptions: {
      rowHeaders: requireBool(requireProperty(soObj, 'rowHeaders'), 'styleOptions.rowHeaders'),
      columnHeaders: requireBool(requireProperty(soObj, 'columnHeaders'), 'styleOptions.columnHeaders'),
      bandedRows: requireBool(requireProperty(soObj, 'bandedRows'), 'styleOptions.bandedRows'),
      bandedColumns: requireBool(requireProperty(soObj, 'bandedColumns'), 'styleOptions.bandedColumns'),
    },
    ...(Object.hasOwn(obj, 'collapsedKeys') ? { collapsedKeys: readPivotStringList(obj.collapsedKeys, 'collapsedKeys') } : {}),
  };
}

function readChartShapeStyle(raw: unknown, prop: string): ChartShapeStyle {
  const obj = requireObject(raw, prop);
  rejectUnknown(obj, 'fillRgb', 'borderRgb', 'borderWidth');
  return {
    ...(Object.hasOwn(obj, 'fillRgb') ? { fillRgb: requireString(obj.fillRgb, `${prop}.fillRgb`) } : {}),
    ...(Object.hasOwn(obj, 'borderRgb') ? { borderRgb: requireString(obj.borderRgb, `${prop}.borderRgb`) } : {}),
    ...(Object.hasOwn(obj, 'borderWidth') ? { borderWidth: requireFinite(obj.borderWidth, `${prop}.borderWidth`) } : {}),
  };
}

function readChartTitle(raw: unknown, prop: string): ChartTitleConfig {
  const obj = requireObject(raw, prop);
  rejectUnknown(obj, 'show', 'text', 'formulaRef');
  return {
    show: requireBool(requireProperty(obj, 'show'), `${prop}.show`),
    ...(Object.hasOwn(obj, 'text') ? { text: requireString(obj.text, `${prop}.text`) } : {}),
    ...(Object.hasOwn(obj, 'formulaRef') ? { formulaRef: requireString(obj.formulaRef, `${prop}.formulaRef`) } : {}),
  };
}

function readChartDataLabels(raw: unknown, prop: string): ChartDataLabelsConfig {
  const obj = requireObject(raw, prop);
  rejectUnknown(obj, 'show', 'position', 'showValue', 'showCategoryName', 'showSeriesName', 'showPercentage', 'separator', 'numberFormat');
  return {
    show: requireBool(requireProperty(obj, 'show'), `${prop}.show`),
    ...(Object.hasOwn(obj, 'position') ? { position: requireString(obj.position, `${prop}.position`) as ChartDataLabelPosition } : {}),
    ...(Object.hasOwn(obj, 'showValue') ? { showValue: requireBool(obj.showValue, `${prop}.showValue`) } : {}),
    ...(Object.hasOwn(obj, 'showCategoryName') ? { showCategoryName: requireBool(obj.showCategoryName, `${prop}.showCategoryName`) } : {}),
    ...(Object.hasOwn(obj, 'showSeriesName') ? { showSeriesName: requireBool(obj.showSeriesName, `${prop}.showSeriesName`) } : {}),
    ...(Object.hasOwn(obj, 'showPercentage') ? { showPercentage: requireBool(obj.showPercentage, `${prop}.showPercentage`) } : {}),
    ...(Object.hasOwn(obj, 'separator') ? { separator: requireString(obj.separator, `${prop}.separator`) } : {}),
    ...(Object.hasOwn(obj, 'numberFormat') ? { numberFormat: requireString(obj.numberFormat, `${prop}.numberFormat`) } : {}),
  };
}

function readChartAxis(raw: unknown, prop: string): ChartAxisConfig {
  const obj = requireObject(raw, prop);
  rejectUnknown(
    obj,
    'show', 'title', 'min', 'max', 'majorUnit', 'minorUnit', 'logarithmic', 'logBase',
    'reverseOrder', 'crossesAt', 'displayUnits', 'majorTick', 'minorTick', 'labelPosition',
    'numberFormat', 'sourceLinked',
  );
  let crossesAt: ChartAxisConfig['crossesAt'];
  if (Object.hasOwn(obj, 'crossesAt')) {
    if (typeof obj.crossesAt === 'number') crossesAt = requireFinite(obj.crossesAt, `${prop}.crossesAt`);
    else crossesAt = requireString(obj.crossesAt, `${prop}.crossesAt`) as 'min' | 'max' | 'auto';
  }
  return {
    show: requireBool(requireProperty(obj, 'show'), `${prop}.show`),
    ...(Object.hasOwn(obj, 'title') ? { title: readChartTitle(obj.title, `${prop}.title`) } : {}),
    ...(Object.hasOwn(obj, 'min') ? { min: requireFinite(obj.min, `${prop}.min`) } : {}),
    ...(Object.hasOwn(obj, 'max') ? { max: requireFinite(obj.max, `${prop}.max`) } : {}),
    ...(Object.hasOwn(obj, 'majorUnit') ? { majorUnit: requireFinite(obj.majorUnit, `${prop}.majorUnit`) } : {}),
    ...(Object.hasOwn(obj, 'minorUnit') ? { minorUnit: requireFinite(obj.minorUnit, `${prop}.minorUnit`) } : {}),
    ...(Object.hasOwn(obj, 'logarithmic') ? { logarithmic: requireBool(obj.logarithmic, `${prop}.logarithmic`) } : {}),
    ...(Object.hasOwn(obj, 'logBase') ? { logBase: requireFinite(obj.logBase, `${prop}.logBase`) } : {}),
    ...(Object.hasOwn(obj, 'reverseOrder') ? { reverseOrder: requireBool(obj.reverseOrder, `${prop}.reverseOrder`) } : {}),
    ...(crossesAt !== undefined ? { crossesAt } : {}),
    ...(Object.hasOwn(obj, 'displayUnits') ? { displayUnits: requireString(obj.displayUnits, `${prop}.displayUnits`) as ChartAxisDisplayUnits } : {}),
    ...(Object.hasOwn(obj, 'majorTick') ? { majorTick: requireString(obj.majorTick, `${prop}.majorTick`) as ChartTickMark } : {}),
    ...(Object.hasOwn(obj, 'minorTick') ? { minorTick: requireString(obj.minorTick, `${prop}.minorTick`) as ChartTickMark } : {}),
    ...(Object.hasOwn(obj, 'labelPosition') ? { labelPosition: requireString(obj.labelPosition, `${prop}.labelPosition`) as ChartAxisLabelPosition } : {}),
    ...(Object.hasOwn(obj, 'numberFormat') ? { numberFormat: requireString(obj.numberFormat, `${prop}.numberFormat`) } : {}),
    ...(Object.hasOwn(obj, 'sourceLinked') ? { sourceLinked: requireBool(obj.sourceLinked, `${prop}.sourceLinked`) } : {}),
  };
}

function readChartElements(raw: unknown): ChartElements {
  const obj = requireObject(raw, 'elements');
  rejectUnknown(obj, 'title', 'axes', 'gridlines', 'legend', 'dataLabels', 'dataTable');
  let axes: ChartAxesConfig | undefined;
  if (Object.hasOwn(obj, 'axes')) {
    const aObj = requireObject(obj.axes, 'elements.axes');
    rejectUnknown(aObj, 'category', 'value', 'series', 'secondaryCategory', 'secondaryValue');
    axes = {
      ...(Object.hasOwn(aObj, 'category') ? { category: readChartAxis(aObj.category, 'elements.axes.category') } : {}),
      ...(Object.hasOwn(aObj, 'value') ? { value: readChartAxis(aObj.value, 'elements.axes.value') } : {}),
      ...(Object.hasOwn(aObj, 'series') ? { series: readChartAxis(aObj.series, 'elements.axes.series') } : {}),
      ...(Object.hasOwn(aObj, 'secondaryCategory') ? { secondaryCategory: readChartAxis(aObj.secondaryCategory, 'elements.axes.secondaryCategory') } : {}),
      ...(Object.hasOwn(aObj, 'secondaryValue') ? { secondaryValue: readChartAxis(aObj.secondaryValue, 'elements.axes.secondaryValue') } : {}),
    };
  }
  let legend: ChartLegendConfig | undefined;
  if (Object.hasOwn(obj, 'legend')) {
    const lObj = requireObject(obj.legend, 'elements.legend');
    rejectUnknown(lObj, 'show', 'position');
    legend = {
      show: requireBool(requireProperty(lObj, 'show'), 'elements.legend.show'),
      position: requireString(requireProperty(lObj, 'position'), 'elements.legend.position') as ChartLegendConfig['position'],
    };
  }
  let gridlines: ChartElements['gridlines'];
  if (Object.hasOwn(obj, 'gridlines')) {
    const gObj = requireObject(obj.gridlines, 'elements.gridlines');
    rejectUnknown(gObj, 'primaryMajorHorizontal', 'primaryMinorHorizontal', 'primaryMajorVertical', 'primaryMinorVertical');
    gridlines = {
      ...(Object.hasOwn(gObj, 'primaryMajorHorizontal') ? { primaryMajorHorizontal: requireBool(gObj.primaryMajorHorizontal, 'primaryMajorHorizontal') } : {}),
      ...(Object.hasOwn(gObj, 'primaryMinorHorizontal') ? { primaryMinorHorizontal: requireBool(gObj.primaryMinorHorizontal, 'primaryMinorHorizontal') } : {}),
      ...(Object.hasOwn(gObj, 'primaryMajorVertical') ? { primaryMajorVertical: requireBool(gObj.primaryMajorVertical, 'primaryMajorVertical') } : {}),
      ...(Object.hasOwn(gObj, 'primaryMinorVertical') ? { primaryMinorVertical: requireBool(gObj.primaryMinorVertical, 'primaryMinorVertical') } : {}),
    };
  }
  let dataTable: ChartElements['dataTable'];
  if (Object.hasOwn(obj, 'dataTable')) {
    const dtObj = requireObject(obj.dataTable, 'elements.dataTable');
    rejectUnknown(dtObj, 'show', 'showLegendKeys');
    dataTable = {
      show: requireBool(requireProperty(dtObj, 'show'), 'elements.dataTable.show'),
      ...(Object.hasOwn(dtObj, 'showLegendKeys') ? { showLegendKeys: requireBool(dtObj.showLegendKeys, 'elements.dataTable.showLegendKeys') } : {}),
    };
  }
  return {
    ...(Object.hasOwn(obj, 'title') ? { title: readChartTitle(obj.title, 'elements.title') } : {}),
    ...(axes ? { axes } : {}),
    ...(gridlines ? { gridlines } : {}),
    ...(legend ? { legend } : {}),
    ...(Object.hasOwn(obj, 'dataLabels') ? { dataLabels: readChartDataLabels(obj.dataLabels, 'elements.dataLabels') } : {}),
    ...(dataTable ? { dataTable } : {}),
  };
}

function readChartPointOverride(raw: unknown): ChartPointOverride {
  const obj = requireObject(raw, 'pointOverride');
  rejectUnknown(obj, 'index', 'isTotal', 'explosion', 'fillRgb', 'borderRgb');
  return {
    index: requireInt(requireProperty(obj, 'index'), 'pointOverride.index'),
    ...(Object.hasOwn(obj, 'isTotal') ? { isTotal: requireBool(obj.isTotal, 'pointOverride.isTotal') } : {}),
    ...(Object.hasOwn(obj, 'explosion') ? { explosion: requireFinite(obj.explosion, 'pointOverride.explosion') } : {}),
    ...(Object.hasOwn(obj, 'fillRgb') ? { fillRgb: requireString(obj.fillRgb, 'pointOverride.fillRgb') } : {}),
    ...(Object.hasOwn(obj, 'borderRgb') ? { borderRgb: requireString(obj.borderRgb, 'pointOverride.borderRgb') } : {}),
  };
}

function readChartTrendline(raw: unknown): ChartTrendline {
  const obj = requireObject(raw, 'trendline');
  rejectUnknown(
    obj,
    'id', 'type', 'polynomialOrder', 'period', 'forward', 'backward',
    'intercept', 'displayEquation', 'displayRSquared', 'name', 'colorRgb',
  );
  return {
    id: requireGuid(requireProperty(obj, 'id'), 'trendline.id'),
    type: requireString(requireProperty(obj, 'type'), 'trendline.type') as ChartTrendline['type'],
    ...(Object.hasOwn(obj, 'polynomialOrder') ? { polynomialOrder: requireInt(obj.polynomialOrder, 'trendline.polynomialOrder') } : {}),
    ...(Object.hasOwn(obj, 'period') ? { period: requireInt(obj.period, 'trendline.period') } : {}),
    ...(Object.hasOwn(obj, 'forward') ? { forward: requireFinite(obj.forward, 'trendline.forward') } : {}),
    ...(Object.hasOwn(obj, 'backward') ? { backward: requireFinite(obj.backward, 'trendline.backward') } : {}),
    ...(Object.hasOwn(obj, 'intercept') ? { intercept: requireFinite(obj.intercept, 'trendline.intercept') } : {}),
    ...(Object.hasOwn(obj, 'displayEquation') ? { displayEquation: requireBool(obj.displayEquation, 'trendline.displayEquation') } : {}),
    ...(Object.hasOwn(obj, 'displayRSquared') ? { displayRSquared: requireBool(obj.displayRSquared, 'trendline.displayRSquared') } : {}),
    ...(Object.hasOwn(obj, 'name') ? { name: requireString(obj.name, 'trendline.name') } : {}),
    ...(Object.hasOwn(obj, 'colorRgb') ? { colorRgb: requireString(obj.colorRgb, 'trendline.colorRgb') } : {}),
  };
}

function readChartErrorBars(raw: unknown): ChartErrorBars {
  const obj = requireObject(raw, 'errorBars');
  rejectUnknown(obj, 'direction', 'type', 'value', 'plusRef', 'minusRef', 'cap');
  return {
    direction: requireString(requireProperty(obj, 'direction'), 'errorBars.direction') as ChartErrorBars['direction'],
    type: requireString(requireProperty(obj, 'type'), 'errorBars.type') as ChartErrorBars['type'],
    ...(Object.hasOwn(obj, 'value') ? { value: requireFinite(obj.value, 'errorBars.value') } : {}),
    ...(Object.hasOwn(obj, 'plusRef') ? { plusRef: requireString(obj.plusRef, 'errorBars.plusRef') } : {}),
    ...(Object.hasOwn(obj, 'minusRef') ? { minusRef: requireString(obj.minusRef, 'errorBars.minusRef') } : {}),
    ...(Object.hasOwn(obj, 'cap') ? { cap: requireBool(obj.cap, 'errorBars.cap') } : {}),
  };
}

function readChartSeries(raw: unknown): ChartSeries {
  const obj = requireObject(raw, 'series');
  rejectUnknown(
    obj,
    'id', 'name', 'nameRef', 'categoriesRef', 'valuesRef', 'xValuesRef', 'bubbleSizesRef',
    'chartType', 'secondaryAxis', 'hidden', 'colorIndex', 'fillRgb', 'borderRgb', 'lineWidth',
    'smooth', 'markers', 'gapWidth', 'overlap', 'explosion', 'holeSize', 'firstSliceAngle',
    'binMode', 'binWidth', 'binCount', 'overflowBin', 'underflowBin', 'quartileMethod',
    'showInnerPoints', 'showOutlierPoints', 'showMeanMarkers', 'showMeanLine',
    'showConnectorLines', 'pointOverrides', 'dataLabels', 'trendlines', 'errorBars',
  );
  let pointOverrides: ChartPointOverride[] | undefined;
  if (Object.hasOwn(obj, 'pointOverrides')) {
    if (!Array.isArray(obj.pointOverrides)) throw new PackageException('series.pointOverrides must be an array.');
    pointOverrides = obj.pointOverrides.map(readChartPointOverride);
  }
  let trendlines: ChartTrendline[] | undefined;
  if (Object.hasOwn(obj, 'trendlines')) {
    if (!Array.isArray(obj.trendlines)) throw new PackageException('series.trendlines must be an array.');
    trendlines = obj.trendlines.map(readChartTrendline);
  }
  return {
    id: requireGuid(requireProperty(obj, 'id'), 'series.id'),
    ...(Object.hasOwn(obj, 'name') ? { name: requireString(obj.name, 'series.name') } : {}),
    ...(Object.hasOwn(obj, 'nameRef') ? { nameRef: requireString(obj.nameRef, 'series.nameRef') } : {}),
    ...(Object.hasOwn(obj, 'categoriesRef') ? { categoriesRef: requireString(obj.categoriesRef, 'series.categoriesRef') } : {}),
    valuesRef: requireString(requireProperty(obj, 'valuesRef'), 'series.valuesRef'),
    ...(Object.hasOwn(obj, 'xValuesRef') ? { xValuesRef: requireString(obj.xValuesRef, 'series.xValuesRef') } : {}),
    ...(Object.hasOwn(obj, 'bubbleSizesRef') ? { bubbleSizesRef: requireString(obj.bubbleSizesRef, 'series.bubbleSizesRef') } : {}),
    ...(Object.hasOwn(obj, 'chartType') ? { chartType: requireString(obj.chartType, 'series.chartType') as ChartType } : {}),
    ...(Object.hasOwn(obj, 'secondaryAxis') ? { secondaryAxis: requireBool(obj.secondaryAxis, 'series.secondaryAxis') } : {}),
    ...(Object.hasOwn(obj, 'hidden') ? { hidden: requireBool(obj.hidden, 'series.hidden') } : {}),
    ...(Object.hasOwn(obj, 'colorIndex') ? { colorIndex: requireInt(obj.colorIndex, 'series.colorIndex') } : {}),
    ...(Object.hasOwn(obj, 'fillRgb') ? { fillRgb: requireString(obj.fillRgb, 'series.fillRgb') } : {}),
    ...(Object.hasOwn(obj, 'borderRgb') ? { borderRgb: requireString(obj.borderRgb, 'series.borderRgb') } : {}),
    ...(Object.hasOwn(obj, 'lineWidth') ? { lineWidth: requireFinite(obj.lineWidth, 'series.lineWidth') } : {}),
    ...(Object.hasOwn(obj, 'smooth') ? { smooth: requireBool(obj.smooth, 'series.smooth') } : {}),
    ...(Object.hasOwn(obj, 'markers') ? { markers: requireBool(obj.markers, 'series.markers') } : {}),
    ...(Object.hasOwn(obj, 'gapWidth') ? { gapWidth: requireFinite(obj.gapWidth, 'series.gapWidth') } : {}),
    ...(Object.hasOwn(obj, 'overlap') ? { overlap: requireFinite(obj.overlap, 'series.overlap') } : {}),
    ...(Object.hasOwn(obj, 'explosion') ? { explosion: requireFinite(obj.explosion, 'series.explosion') } : {}),
    ...(Object.hasOwn(obj, 'holeSize') ? { holeSize: requireFinite(obj.holeSize, 'series.holeSize') } : {}),
    ...(Object.hasOwn(obj, 'firstSliceAngle') ? { firstSliceAngle: requireFinite(obj.firstSliceAngle, 'series.firstSliceAngle') } : {}),
    ...(Object.hasOwn(obj, 'binMode') ? { binMode: requireString(obj.binMode, 'series.binMode') as ChartBinMode } : {}),
    ...(Object.hasOwn(obj, 'binWidth') ? { binWidth: requireFinite(obj.binWidth, 'series.binWidth') } : {}),
    ...(Object.hasOwn(obj, 'binCount') ? { binCount: requireInt(obj.binCount, 'series.binCount') } : {}),
    ...(Object.hasOwn(obj, 'overflowBin') ? { overflowBin: requireFinite(obj.overflowBin, 'series.overflowBin') } : {}),
    ...(Object.hasOwn(obj, 'underflowBin') ? { underflowBin: requireFinite(obj.underflowBin, 'series.underflowBin') } : {}),
    ...(Object.hasOwn(obj, 'quartileMethod') ? { quartileMethod: requireString(obj.quartileMethod, 'series.quartileMethod') as ChartQuartileMethod } : {}),
    ...(Object.hasOwn(obj, 'showInnerPoints') ? { showInnerPoints: requireBool(obj.showInnerPoints, 'series.showInnerPoints') } : {}),
    ...(Object.hasOwn(obj, 'showOutlierPoints') ? { showOutlierPoints: requireBool(obj.showOutlierPoints, 'series.showOutlierPoints') } : {}),
    ...(Object.hasOwn(obj, 'showMeanMarkers') ? { showMeanMarkers: requireBool(obj.showMeanMarkers, 'series.showMeanMarkers') } : {}),
    ...(Object.hasOwn(obj, 'showMeanLine') ? { showMeanLine: requireBool(obj.showMeanLine, 'series.showMeanLine') } : {}),
    ...(Object.hasOwn(obj, 'showConnectorLines') ? { showConnectorLines: requireBool(obj.showConnectorLines, 'series.showConnectorLines') } : {}),
    ...(pointOverrides ? { pointOverrides } : {}),
    ...(Object.hasOwn(obj, 'dataLabels') ? { dataLabels: readChartDataLabels(obj.dataLabels, 'series.dataLabels') } : {}),
    ...(trendlines ? { trendlines } : {}),
    ...(Object.hasOwn(obj, 'errorBars') ? { errorBars: readChartErrorBars(obj.errorBars) } : {}),
  };
}

function readChart3DView(raw: unknown, prop: string): Chart3DView {
  const obj = requireObject(raw, prop);
  rejectUnknown(obj, 'rotX', 'rotY', 'perspective', 'depthPercent', 'hPercent', 'rAngAx');
  return {
    ...(Object.hasOwn(obj, 'rotX') ? { rotX: requireFinite(obj.rotX, `${prop}.rotX`) } : {}),
    ...(Object.hasOwn(obj, 'rotY') ? { rotY: requireFinite(obj.rotY, `${prop}.rotY`) } : {}),
    ...(Object.hasOwn(obj, 'perspective') ? { perspective: requireFinite(obj.perspective, `${prop}.perspective`) } : {}),
    ...(Object.hasOwn(obj, 'depthPercent') ? { depthPercent: requireFinite(obj.depthPercent, `${prop}.depthPercent`) } : {}),
    ...(Object.hasOwn(obj, 'hPercent') ? { hPercent: requireFinite(obj.hPercent, `${prop}.hPercent`) } : {}),
    ...(Object.hasOwn(obj, 'rAngAx') ? { rAngAx: requireBool(obj.rAngAx, `${prop}.rAngAx`) } : {}),
  };
}

function readChartDocument(raw: unknown): ChartDocument {
  const obj = requireObject(raw, 'chart');
  rejectUnknown(
    obj,
    'id', 'name', 'chartType', 'placement', 'source', 'seriesBy', 'series',
    'elements', 'hiddenEmptyMode', 'showHiddenCells', 'hiddenCategories', 'showFieldButtons',
    'styleId', 'paletteId', 'view3D', 'chartAreaStyle', 'plotAreaStyle', 'altText', 'decorative', 'groupId',
  );
  const pObj = requireObject(requireProperty(obj, 'placement'), 'placement');
  rejectUnknown(pObj, 'sheetId', 'row', 'column', 'offsetX', 'offsetY', 'width', 'height', 'mode', 'zIndex');
  const placement: ChartPlacement = {
    sheetId: requireGuid(requireProperty(pObj, 'sheetId'), 'placement.sheetId'),
    row: requireInt(requireProperty(pObj, 'row'), 'placement.row'),
    column: requireInt(requireProperty(pObj, 'column'), 'placement.column'),
    offsetX: requireFinite(requireProperty(pObj, 'offsetX'), 'placement.offsetX'),
    offsetY: requireFinite(requireProperty(pObj, 'offsetY'), 'placement.offsetY'),
    width: requireFinite(requireProperty(pObj, 'width'), 'placement.width'),
    height: requireFinite(requireProperty(pObj, 'height'), 'placement.height'),
    ...(Object.hasOwn(pObj, 'mode') ? { mode: requireString(pObj.mode, 'placement.mode') as ChartPlacementMode } : {}),
    ...(Object.hasOwn(pObj, 'zIndex') ? { zIndex: requireInt(pObj.zIndex, 'placement.zIndex') } : {}),
  };

  const sObj = requireObject(requireProperty(obj, 'source'), 'source');
  const sKind = requireString(requireProperty(sObj, 'kind'), 'source.kind');
  let source: ChartSource;
  if (sKind === 'range') {
    rejectUnknown(sObj, 'kind', 'formula');
    source = { kind: 'range', formula: requireString(requireProperty(sObj, 'formula'), 'source.formula') };
  } else if (sKind === 'table') {
    rejectUnknown(sObj, 'kind', 'tableId');
    source = { kind: 'table', tableId: requireGuid(requireProperty(sObj, 'tableId'), 'source.tableId') };
  } else if (sKind === 'pivot') {
    rejectUnknown(sObj, 'kind', 'pivotId');
    source = { kind: 'pivot', pivotId: requireGuid(requireProperty(sObj, 'pivotId'), 'source.pivotId') };
  } else {
    throw new PackageException(`Invalid chart source kind '${sKind}'.`);
  }

  const seriesRaw = requireProperty(obj, 'series');
  if (!Array.isArray(seriesRaw)) {
    throw new PackageException('chart.series must be an array.');
  }

  let hiddenCategories: number[] | undefined;
  if (Object.hasOwn(obj, 'hiddenCategories')) {
    if (!Array.isArray(obj.hiddenCategories)) {
      throw new PackageException('chart.hiddenCategories must be an array.');
    }
    hiddenCategories = obj.hiddenCategories.map((val, i) => requireInt(val, `hiddenCategories[${i}]`));
  }

  return {
    id: requireGuid(requireProperty(obj, 'id'), 'id'),
    name: requireString(requireProperty(obj, 'name'), 'name'),
    chartType: requireString(requireProperty(obj, 'chartType'), 'chartType') as ChartType,
    placement,
    source,
    seriesBy: requireString(requireProperty(obj, 'seriesBy'), 'seriesBy') as 'columns' | 'rows',
    series: seriesRaw.map(readChartSeries),
    elements: readChartElements(requireProperty(obj, 'elements')),
    hiddenEmptyMode: requireString(requireProperty(obj, 'hiddenEmptyMode'), 'hiddenEmptyMode') as ChartHiddenEmptyMode,
    showHiddenCells: requireBool(requireProperty(obj, 'showHiddenCells'), 'showHiddenCells'),
    ...(hiddenCategories !== undefined ? { hiddenCategories } : {}),
    ...(Object.hasOwn(obj, 'showFieldButtons') ? { showFieldButtons: requireBool(obj.showFieldButtons, 'showFieldButtons') } : {}),
    styleId: requireInt(requireProperty(obj, 'styleId'), 'styleId'),
    paletteId: requireString(requireProperty(obj, 'paletteId'), 'paletteId'),
    ...(Object.hasOwn(obj, 'view3D') ? { view3D: readChart3DView(obj.view3D, 'view3D') } : {}),
    ...(Object.hasOwn(obj, 'chartAreaStyle') ? { chartAreaStyle: readChartShapeStyle(obj.chartAreaStyle, 'chartAreaStyle') } : {}),
    ...(Object.hasOwn(obj, 'plotAreaStyle') ? { plotAreaStyle: readChartShapeStyle(obj.plotAreaStyle, 'plotAreaStyle') } : {}),
    ...(Object.hasOwn(obj, 'altText') ? { altText: requireString(obj.altText, 'altText') } : {}),
    ...(Object.hasOwn(obj, 'decorative') ? { decorative: requireBool(obj.decorative, 'decorative') } : {}),
    ...(Object.hasOwn(obj, 'groupId') ? { groupId: requireGuid(obj.groupId, 'groupId') } : {}),
  };
}

function readMediaAsset(
  raw: unknown,
  mediaBytes: Map<string, Uint8Array>,
  seenPaths: Set<string>,
): MediaAsset {
  const obj = requireObject(raw, 'media');
  rejectUnknown(obj, 'id', 'mimeType', 'width', 'height', 'fileName', 'path');
  const id = requireGuid(requireProperty(obj, 'id'), 'media.id');
  const mimeType = requireString(requireProperty(obj, 'mimeType'), 'media.mimeType') as MediaMimeType;
  const width = requireInt(requireProperty(obj, 'width'), 'media.width');
  const height = requireInt(requireProperty(obj, 'height'), 'media.height');
  const path = requireString(requireProperty(obj, 'path'), 'media.path').replaceAll('\\', '/');
  const lowerPath = path.toLowerCase();
  if (!mediaEntryRegex.test(path) || seenPaths.has(lowerPath)) {
    throw new PackageException(`Invalid or duplicate media path '${path}'.`);
  }
  const bytes = mediaBytes.get(lowerPath);
  if (!bytes) {
    throw new PackageException(`Media file ${path} is missing.`);
  }
  seenPaths.add(lowerPath);
  const maxBytes = mimeType === 'image/svg+xml' ? mediaLimits.maxSvgBytes : mediaLimits.maxBytes;
  if (bytes.length > maxBytes) {
    throw new PackageException(`Media file ${path} exceeds size limit.`);
  }
  const inspected = inspectMediaBytes(mimeType, bytes);
  const finalBytes = inspected.sanitizedBytes ?? bytes;
  const dataBase64 = encodeBase64Bytes(finalBytes);
  return {
    id,
    mimeType,
    dataBase64,
    width: inspected.width || width,
    height: inspected.height || height,
    ...(Object.hasOwn(obj, 'fileName') ? { fileName: requireString(obj.fileName, 'media.fileName') } : {}),
  };
}

function readDrawingPlacement(raw: unknown): DrawingPlacement {
  const pObj = requireObject(raw, 'drawing.placement');
  rejectUnknown(
    pObj,
    'sheetId', 'row', 'column', 'offsetX', 'offsetY', 'width', 'height', 'mode', 'zIndex', 'rotation', 'flipH', 'flipV',
  );
  return {
    sheetId: requireGuid(requireProperty(pObj, 'sheetId'), 'placement.sheetId'),
    row: requireInt(requireProperty(pObj, 'row'), 'placement.row'),
    column: requireInt(requireProperty(pObj, 'column'), 'placement.column'),
    offsetX: requireFinite(requireProperty(pObj, 'offsetX'), 'placement.offsetX'),
    offsetY: requireFinite(requireProperty(pObj, 'offsetY'), 'placement.offsetY'),
    width: requireFinite(requireProperty(pObj, 'width'), 'placement.width'),
    height: requireFinite(requireProperty(pObj, 'height'), 'placement.height'),
    ...(Object.hasOwn(pObj, 'mode') ? { mode: requireString(pObj.mode, 'placement.mode') as DrawingPlacementMode } : {}),
    ...(Object.hasOwn(pObj, 'zIndex') ? { zIndex: requireInt(pObj.zIndex, 'placement.zIndex') } : {}),
    ...(Object.hasOwn(pObj, 'rotation') ? { rotation: requireFinite(pObj.rotation, 'placement.rotation') } : {}),
    ...(Object.hasOwn(pObj, 'flipH') ? { flipH: requireBool(pObj.flipH, 'placement.flipH') } : {}),
    ...(Object.hasOwn(pObj, 'flipV') ? { flipV: requireBool(pObj.flipV, 'placement.flipV') } : {}),
  };
}

function readDrawingBorderStyle(raw: unknown, label: string): DrawingBorderStyle {
  const bObj = requireObject(raw, label);
  rejectUnknown(bObj, 'colorRgb', 'width', 'dash', 'sketch');
  return {
    ...(Object.hasOwn(bObj, 'colorRgb') ? { colorRgb: requireString(bObj.colorRgb, `${label}.colorRgb`) } : {}),
    ...(Object.hasOwn(bObj, 'width') ? { width: requireFinite(bObj.width, `${label}.width`) } : {}),
    ...(Object.hasOwn(bObj, 'dash') ? { dash: requireString(bObj.dash, `${label}.dash`) as DrawingLineDash } : {}),
    ...(Object.hasOwn(bObj, 'sketch') ? { sketch: requireString(bObj.sketch, `${label}.sketch`) as DrawingLineSketch } : {}),
  };
}

function readDrawingAdjustmentsMap(raw: unknown, label: string): Record<string, number> {
  const adjObj = requireObject(raw, label);
  const out: Record<string, number> = {};
  for (const [key, val] of Object.entries(adjObj)) {
    out[key] = requireFinite(val, `${label}.${key}`);
  }
  return out;
}

function readDrawingCommonMetadata(obj: Record<string, unknown>) {
  let hyperlink: DrawingHyperlink | undefined;
  if (Object.hasOwn(obj, 'hyperlink')) {
    const hObj = requireObject(obj.hyperlink, 'drawing.hyperlink');
    rejectUnknown(hObj, 'target', 'location', 'tooltip');
    const target = Object.hasOwn(hObj, 'target') ? requireString(hObj.target, 'hyperlink.target') : undefined;
    if (target !== undefined && !isValidHyperlinkTarget(target)) {
      throw new PackageException(`Invalid drawing hyperlink target '${target}'.`);
    }
    const location = Object.hasOwn(hObj, 'location') ? requireString(hObj.location, 'hyperlink.location') : undefined;
    const tooltip = Object.hasOwn(hObj, 'tooltip') ? requireString(hObj.tooltip, 'hyperlink.tooltip') : undefined;
    hyperlink = {
      ...(target !== undefined ? { target } : {}),
      ...(location !== undefined ? { location } : {}),
      ...(tooltip !== undefined ? { tooltip } : {}),
    };
  }
  return {
    ...(Object.hasOwn(obj, 'opacity') ? { opacity: requireFinite(obj.opacity, 'opacity') } : {}),
    ...(Object.hasOwn(obj, 'altText') ? { altText: requireString(obj.altText, 'altText') } : {}),
    ...(Object.hasOwn(obj, 'decorative') ? { decorative: requireBool(obj.decorative, 'decorative') } : {}),
    ...(hyperlink !== undefined ? { hyperlink } : {}),
    ...(Object.hasOwn(obj, 'groupId') ? { groupId: requireGuid(obj.groupId, 'groupId') } : {}),
    ...(Object.hasOwn(obj, 'hidden') ? { hidden: requireBool(obj.hidden, 'hidden') } : {}),
  };
}

function readDrawing3dBevel(raw: unknown, label: string): Drawing3dBevel {
  const bObj = requireObject(raw, label);
  rejectUnknown(bObj, 'preset', 'widthPt', 'heightPt');
  const preset = requireString(requireProperty(bObj, 'preset'), `${label}.preset`);
  if (!isValidDrawing3dBevelPreset(preset)) {
    throw new PackageException(`Invalid ${label}.preset.`);
  }
  return {
    preset,
    widthPt: requireFinite(requireProperty(bObj, 'widthPt'), `${label}.widthPt`),
    heightPt: requireFinite(requireProperty(bObj, 'heightPt'), `${label}.heightPt`),
  };
}

function readDrawing3dEffects(raw: unknown): Drawing3dEffects {
  const fObj = requireObject(raw, 'effects.format3d');
  rejectUnknown(
    fObj,
    'topBevel', 'bottomBevel', 'extrusionH', 'extrusionColorRgb', 'contourW', 'contourColorRgb',
    'material', 'lightRig', 'lightDir', 'lightAngle', 'rotX', 'rotY', 'rotZ', 'fov',
    'distanceFromGroundPt', 'cameraPreset',
  );
  const material = Object.hasOwn(fObj, 'material') ? requireString(fObj.material, 'format3d.material') : undefined;
  if (material !== undefined && !isValidDrawing3dMaterial(material)) {
    throw new PackageException('Invalid format3d.material.');
  }
  const lightRig = Object.hasOwn(fObj, 'lightRig') ? requireString(fObj.lightRig, 'format3d.lightRig') : undefined;
  if (lightRig !== undefined && !isValidDrawing3dLightRig(lightRig)) {
    throw new PackageException('Invalid format3d.lightRig.');
  }
  const lightDir = Object.hasOwn(fObj, 'lightDir') ? requireString(fObj.lightDir, 'format3d.lightDir') : undefined;
  if (lightDir !== undefined && !isValidDrawing3dLightDirection(lightDir)) {
    throw new PackageException('Invalid format3d.lightDir.');
  }
  return {
    ...(Object.hasOwn(fObj, 'topBevel') ? { topBevel: readDrawing3dBevel(fObj.topBevel, 'format3d.topBevel') } : {}),
    ...(Object.hasOwn(fObj, 'bottomBevel') ? { bottomBevel: readDrawing3dBevel(fObj.bottomBevel, 'format3d.bottomBevel') } : {}),
    ...(Object.hasOwn(fObj, 'extrusionH') ? { extrusionH: requireFinite(fObj.extrusionH, 'format3d.extrusionH') } : {}),
    ...(Object.hasOwn(fObj, 'extrusionColorRgb') ? { extrusionColorRgb: requireString(fObj.extrusionColorRgb, 'format3d.extrusionColorRgb') } : {}),
    ...(Object.hasOwn(fObj, 'contourW') ? { contourW: requireFinite(fObj.contourW, 'format3d.contourW') } : {}),
    ...(Object.hasOwn(fObj, 'contourColorRgb') ? { contourColorRgb: requireString(fObj.contourColorRgb, 'format3d.contourColorRgb') } : {}),
    ...(material !== undefined ? { material } : {}),
    ...(lightRig !== undefined ? { lightRig } : {}),
    ...(lightDir !== undefined ? { lightDir } : {}),
    ...(Object.hasOwn(fObj, 'lightAngle') ? { lightAngle: requireFinite(fObj.lightAngle, 'format3d.lightAngle') } : {}),
    ...(Object.hasOwn(fObj, 'rotX') ? { rotX: requireFinite(fObj.rotX, 'format3d.rotX') } : {}),
    ...(Object.hasOwn(fObj, 'rotY') ? { rotY: requireFinite(fObj.rotY, 'format3d.rotY') } : {}),
    ...(Object.hasOwn(fObj, 'rotZ') ? { rotZ: requireFinite(fObj.rotZ, 'format3d.rotZ') } : {}),
    ...(Object.hasOwn(fObj, 'fov') ? { fov: requireFinite(fObj.fov, 'format3d.fov') } : {}),
    ...(Object.hasOwn(fObj, 'distanceFromGroundPt') ? { distanceFromGroundPt: requireFinite(fObj.distanceFromGroundPt, 'format3d.distanceFromGroundPt') } : {}),
    ...(Object.hasOwn(fObj, 'cameraPreset') ? { cameraPreset: requireString(fObj.cameraPreset, 'format3d.cameraPreset') } : {}),
  };
}

function readDrawingEffects(rawEffects: unknown): PictureEffects {
  const eObj = requireObject(rawEffects, 'drawing.effects');
  rejectUnknown(eObj, 'preset', 'shadow', 'reflection', 'glow', 'softEdges', 'bevel', 'rotation3d', 'borderRadius', 'format3d');
  let glow: PictureGlowEffect | undefined;
  if (Object.hasOwn(eObj, 'glow')) {
    const gObj = requireObject(eObj.glow, 'effects.glow');
    rejectUnknown(gObj, 'colorRgb', 'size');
    glow = {
      colorRgb: requireString(requireProperty(gObj, 'colorRgb'), 'glow.colorRgb'),
      size: requireFinite(requireProperty(gObj, 'size'), 'glow.size'),
    };
  }
  return {
    ...(Object.hasOwn(eObj, 'preset') ? { preset: requireString(eObj.preset, 'effects.preset') } : {}),
    ...(Object.hasOwn(eObj, 'shadow') ? { shadow: requireString(eObj.shadow, 'effects.shadow') } : {}),
    ...(Object.hasOwn(eObj, 'reflection') ? { reflection: requireString(eObj.reflection, 'effects.reflection') } : {}),
    ...(glow !== undefined ? { glow } : {}),
    ...(Object.hasOwn(eObj, 'softEdges') ? { softEdges: requireFinite(eObj.softEdges, 'effects.softEdges') } : {}),
    ...(Object.hasOwn(eObj, 'bevel') ? { bevel: requireString(eObj.bevel, 'effects.bevel') } : {}),
    ...(Object.hasOwn(eObj, 'rotation3d') ? { rotation3d: requireString(eObj.rotation3d, 'effects.rotation3d') } : {}),
    ...(Object.hasOwn(eObj, 'borderRadius') ? { borderRadius: requireString(eObj.borderRadius, 'effects.borderRadius') } : {}),
    ...(Object.hasOwn(eObj, 'format3d') ? { format3d: readDrawing3dEffects(eObj.format3d) } : {}),
  };
}

function requireArray(value: unknown, label: string): readonly unknown[] {
  if (!Array.isArray(value)) {
    throw new PackageException(`Expected array for ${label}.`);
  }
  return value;
}

function readDrawingCustomPaths(raw: unknown): ShapeCustomSubpath[] {
  const arr = requireArray(raw, 'shape.customPaths');
  const readPoint = (rawPt: unknown, label: string): ShapeCustomPoint => {
    const ptObj = requireObject(rawPt, label);
    rejectUnknown(ptObj, 'x', 'y');
    return {
      x: requireFinite(requireProperty(ptObj, 'x'), `${label}.x`),
      y: requireFinite(requireProperty(ptObj, 'y'), `${label}.y`),
    };
  };
  return arr.map((rawSub, sIdx) => {
    const subObj = requireObject(rawSub, `shape.customPaths[${sIdx}]`);
    rejectUnknown(subObj, 'points', 'closed', 'fillRule', 'noFill', 'noStroke');
    const ptsArr = requireArray(requireProperty(subObj, 'points'), `customPaths[${sIdx}].points`);
    const points: ShapeCustomVertex[] = ptsArr.map((rawV, vIdx) => {
      const vObj = requireObject(rawV, `customPaths[${sIdx}].points[${vIdx}]`);
      rejectUnknown(vObj, 'x', 'y', 'cp1', 'cp2', 'kind');
      const kind = Object.hasOwn(vObj, 'kind')
        ? requireString(vObj.kind, 'vertex.kind') as 'line' | 'cubic'
        : undefined;
      return {
        x: requireFinite(requireProperty(vObj, 'x'), 'vertex.x'),
        y: requireFinite(requireProperty(vObj, 'y'), 'vertex.y'),
        ...(Object.hasOwn(vObj, 'cp1') ? { cp1: readPoint(vObj.cp1, 'vertex.cp1') } : {}),
        ...(Object.hasOwn(vObj, 'cp2') ? { cp2: readPoint(vObj.cp2, 'vertex.cp2') } : {}),
        ...(kind !== undefined ? { kind } : {}),
      };
    });
    return {
      points,
      closed: requireBool(requireProperty(subObj, 'closed'), `customPaths[${sIdx}].closed`),
      ...(Object.hasOwn(subObj, 'fillRule') ? { fillRule: requireString(subObj.fillRule, 'subpath.fillRule') as 'evenodd' | 'nonzero' } : {}),
      ...(Object.hasOwn(subObj, 'noFill') ? { noFill: requireBool(subObj.noFill, 'subpath.noFill') } : {}),
      ...(Object.hasOwn(subObj, 'noStroke') ? { noStroke: requireBool(subObj.noStroke, 'subpath.noStroke') } : {}),
    };
  });
}

function readDrawingTextStyleObject(raw: unknown): DrawingTextStyle {
  const tObj = requireObject(raw, 'shape.textStyle');
  rejectUnknown(
    tObj,
    'fontFamily', 'fontSize', 'bold', 'italic', 'underline', 'colorRgb',
    'outlineColorRgb', 'shadow', 'glowColorRgb', 'shadowPreset', 'reflection', 'glow', 'bevel', 'rotation3d', 'transform',
    'align', 'verticalAlign', 'padding',
  );
  let padding: DrawingTextPadding | undefined;
  if (Object.hasOwn(tObj, 'padding')) {
    const padObj = requireObject(tObj.padding, 'textStyle.padding');
    rejectUnknown(padObj, 'top', 'right', 'bottom', 'left');
    padding = {
      top: requireFinite(requireProperty(padObj, 'top'), 'padding.top'),
      right: requireFinite(requireProperty(padObj, 'right'), 'padding.right'),
      bottom: requireFinite(requireProperty(padObj, 'bottom'), 'padding.bottom'),
      left: requireFinite(requireProperty(padObj, 'left'), 'padding.left'),
    };
  }
  let textGlow: PictureGlowEffect | undefined;
  if (Object.hasOwn(tObj, 'glow')) {
    const gObj = requireObject(tObj.glow, 'textStyle.glow');
    rejectUnknown(gObj, 'colorRgb', 'size');
    textGlow = {
      colorRgb: requireString(requireProperty(gObj, 'colorRgb'), 'textStyle.glow.colorRgb'),
      size: requireFinite(requireProperty(gObj, 'size'), 'textStyle.glow.size'),
    };
  }
  return {
    ...(Object.hasOwn(tObj, 'fontFamily') ? { fontFamily: requireString(tObj.fontFamily, 'textStyle.fontFamily') } : {}),
    ...(Object.hasOwn(tObj, 'fontSize') ? { fontSize: requireFinite(tObj.fontSize, 'textStyle.fontSize') } : {}),
    ...(Object.hasOwn(tObj, 'bold') ? { bold: requireBool(tObj.bold, 'textStyle.bold') } : {}),
    ...(Object.hasOwn(tObj, 'italic') ? { italic: requireBool(tObj.italic, 'textStyle.italic') } : {}),
    ...(Object.hasOwn(tObj, 'underline') ? { underline: requireBool(tObj.underline, 'textStyle.underline') } : {}),
    ...(Object.hasOwn(tObj, 'colorRgb') ? { colorRgb: requireString(tObj.colorRgb, 'textStyle.colorRgb') } : {}),
    ...(Object.hasOwn(tObj, 'outlineColorRgb') ? { outlineColorRgb: requireString(tObj.outlineColorRgb, 'textStyle.outlineColorRgb') } : {}),
    ...(Object.hasOwn(tObj, 'shadow') ? { shadow: requireString(tObj.shadow, 'textStyle.shadow') as 'none' | 'drop' | 'glow' } : {}),
    ...(Object.hasOwn(tObj, 'glowColorRgb') ? { glowColorRgb: requireString(tObj.glowColorRgb, 'textStyle.glowColorRgb') } : {}),
    ...(Object.hasOwn(tObj, 'shadowPreset') ? { shadowPreset: requireString(tObj.shadowPreset, 'textStyle.shadowPreset') } : {}),
    ...(Object.hasOwn(tObj, 'reflection') ? { reflection: requireString(tObj.reflection, 'textStyle.reflection') } : {}),
    ...(textGlow !== undefined ? { glow: textGlow } : {}),
    ...(Object.hasOwn(tObj, 'bevel') ? { bevel: requireString(tObj.bevel, 'textStyle.bevel') } : {}),
    ...(Object.hasOwn(tObj, 'rotation3d') ? { rotation3d: requireString(tObj.rotation3d, 'textStyle.rotation3d') } : {}),
    ...(Object.hasOwn(tObj, 'transform') ? { transform: requireString(tObj.transform, 'textStyle.transform') } : {}),
    ...(Object.hasOwn(tObj, 'align') ? { align: requireString(tObj.align, 'textStyle.align') as DrawingTextHorizontalAlign } : {}),
    ...(Object.hasOwn(tObj, 'verticalAlign') ? { verticalAlign: requireString(tObj.verticalAlign, 'textStyle.verticalAlign') as DrawingTextVerticalAlign } : {}),
    ...(padding !== undefined ? { padding } : {}),
  };
}

function readDrawingObject(raw: unknown): DrawingObject {
  const obj = requireObject(raw, 'drawing');
  const kind = requireString(requireProperty(obj, 'kind'), 'drawing.kind');
  const id = requireGuid(requireProperty(obj, 'id'), 'drawing.id');
  const name = requireString(requireProperty(obj, 'name'), 'drawing.name');
  const placement = readDrawingPlacement(requireProperty(obj, 'placement'));

  if (kind === 'shape') {
    rejectUnknown(
      obj,
      'kind', 'id', 'name', 'preset', 'placement', 'fill', 'outline', 'opacity', 'effects', 'adjustments', 'customPaths',
      'text', 'textStyle', 'textRuns', 'lockAspectRatio', 'altText', 'decorative', 'hyperlink', 'groupId', 'hidden',
    );
    let fill: DrawingFillStyle | undefined;
    if (Object.hasOwn(obj, 'fill')) {
      const fObj = requireObject(obj.fill, 'shape.fill');
      rejectUnknown(fObj, 'kind', 'colorRgb', 'gradientVariant', 'textureId', 'mediaId');
      const fillKind = requireString(requireProperty(fObj, 'kind'), 'fill.kind');
      if (fillKind !== 'solid' && fillKind !== 'none' && fillKind !== 'gradient' && fillKind !== 'texture' && fillKind !== 'picture') {
        throw new PackageException(`Invalid shape fill kind '${fillKind}'.`);
      }
      fill = {
        kind: fillKind,
        ...(Object.hasOwn(fObj, 'colorRgb') ? { colorRgb: requireString(fObj.colorRgb, 'fill.colorRgb') } : {}),
        ...(Object.hasOwn(fObj, 'gradientVariant') ? { gradientVariant: requireString(fObj.gradientVariant, 'fill.gradientVariant') } : {}),
        ...(Object.hasOwn(fObj, 'textureId') ? { textureId: requireString(fObj.textureId, 'fill.textureId') } : {}),
        ...(Object.hasOwn(fObj, 'mediaId') ? { mediaId: requireGuid(fObj.mediaId, 'fill.mediaId') } : {}),
      };
    }
    const textStyle = Object.hasOwn(obj, 'textStyle') ? readDrawingTextStyleObject(obj.textStyle) : undefined;
    let textRuns: DrawingTextRun[] | undefined;
    if (Object.hasOwn(obj, 'textRuns')) {
      const arr = requireArray(obj.textRuns, 'shape.textRuns');
      textRuns = arr.map((rawRun, idx) => {
        const rObj = requireObject(rawRun, `shape.textRuns[${idx}]`);
        rejectUnknown(rObj, 'text', 'style');
        const runStyle = Object.hasOwn(rObj, 'style') ? readDrawingTextStyleObject(rObj.style) : undefined;
        return {
          text: requireString(requireProperty(rObj, 'text'), `textRuns[${idx}].text`),
          ...(runStyle !== undefined ? { style: runStyle } : {}),
        };
      });
    }
    return {
      kind: 'shape',
      id,
      name,
      preset: requireString(requireProperty(obj, 'preset'), 'shape.preset') as ShapePreset,
      placement,
      ...(fill !== undefined ? { fill } : {}),
      ...(Object.hasOwn(obj, 'outline') ? { outline: readDrawingBorderStyle(obj.outline, 'shape.outline') } : {}),
      ...(Object.hasOwn(obj, 'effects') ? { effects: readDrawingEffects(obj.effects) } : {}),
      ...(Object.hasOwn(obj, 'adjustments') ? { adjustments: readDrawingAdjustmentsMap(obj.adjustments, 'shape.adjustments') } : {}),
      ...(Object.hasOwn(obj, 'customPaths') ? { customPaths: readDrawingCustomPaths(obj.customPaths) } : {}),
      ...(Object.hasOwn(obj, 'text') ? { text: requireString(obj.text, 'shape.text') } : {}),
      ...(textStyle !== undefined ? { textStyle } : {}),
      ...(textRuns !== undefined ? { textRuns } : {}),
      ...(Object.hasOwn(obj, 'lockAspectRatio') ? { lockAspectRatio: requireBool(obj.lockAspectRatio, 'shape.lockAspectRatio') } : {}),
      ...readDrawingCommonMetadata(obj),
    };
  }

  if (kind === 'connector') {
    rejectUnknown(
      obj,
      'kind', 'id', 'name', 'routing', 'placement', 'startPoint', 'endPoint', 'startArrow', 'endArrow',
      'outline', 'opacity', 'effects', 'adjustments', 'altText', 'decorative', 'hyperlink', 'groupId', 'hidden',
    );
    const readConnectorPoint = (rawPt: unknown, label: string): ConnectorPoint => {
      const ptObj = requireObject(rawPt, label);
      rejectUnknown(ptObj, 'x', 'y');
      return {
        x: requireFinite(requireProperty(ptObj, 'x'), `${label}.x`),
        y: requireFinite(requireProperty(ptObj, 'y'), `${label}.y`),
      };
    };
    return {
      kind: 'connector',
      id,
      name,
      routing: requireString(requireProperty(obj, 'routing'), 'connector.routing') as ConnectorRouting,
      placement,
      startPoint: readConnectorPoint(requireProperty(obj, 'startPoint'), 'connector.startPoint'),
      endPoint: readConnectorPoint(requireProperty(obj, 'endPoint'), 'connector.endPoint'),
      ...(Object.hasOwn(obj, 'startArrow') ? { startArrow: requireString(obj.startArrow, 'connector.startArrow') as ConnectorArrowHead } : {}),
      ...(Object.hasOwn(obj, 'endArrow') ? { endArrow: requireString(obj.endArrow, 'connector.endArrow') as ConnectorArrowHead } : {}),
      ...(Object.hasOwn(obj, 'outline') ? { outline: readDrawingBorderStyle(obj.outline, 'connector.outline') } : {}),
      ...(Object.hasOwn(obj, 'effects') ? { effects: readDrawingEffects(obj.effects) } : {}),
      ...(Object.hasOwn(obj, 'adjustments') ? { adjustments: readDrawingAdjustmentsMap(obj.adjustments, 'connector.adjustments') } : {}),
      ...readDrawingCommonMetadata(obj),
    };
  }

  if (kind !== 'picture') {
    throw new PackageException(`Unsupported drawing kind '${kind}'.`);
  }
  rejectUnknown(
    obj,
    'kind', 'id', 'name', 'mediaId', 'originalMediaId', 'placement', 'inCell', 'lockAspectRatio', 'crop', 'border', 'opacity', 'altText', 'decorative', 'hyperlink', 'adjustments', 'effects', 'groupId', 'hidden',
  );

  let crop: PictureCrop | undefined;
  if (Object.hasOwn(obj, 'crop')) {
    const cObj = requireObject(obj.crop, 'drawing.crop');
    rejectUnknown(cObj, 'top', 'right', 'bottom', 'left');
    crop = {
      top: requireFinite(requireProperty(cObj, 'top'), 'crop.top'),
      right: requireFinite(requireProperty(cObj, 'right'), 'crop.right'),
      bottom: requireFinite(requireProperty(cObj, 'bottom'), 'crop.bottom'),
      left: requireFinite(requireProperty(cObj, 'left'), 'crop.left'),
    };
  }

  const border = Object.hasOwn(obj, 'border') ? readDrawingBorderStyle(obj.border, 'drawing.border') : undefined;

  let adjustments: PictureAdjustments | undefined;
  if (Object.hasOwn(obj, 'adjustments')) {
    const aObj = requireObject(obj.adjustments, 'drawing.adjustments');
    rejectUnknown(aObj, 'sharpness', 'brightness', 'contrast', 'saturation', 'temperature', 'recolor', 'artisticEffect');
    adjustments = {
      ...(Object.hasOwn(aObj, 'sharpness') ? { sharpness: requireFinite(aObj.sharpness, 'adjustments.sharpness') } : {}),
      ...(Object.hasOwn(aObj, 'brightness') ? { brightness: requireFinite(aObj.brightness, 'adjustments.brightness') } : {}),
      ...(Object.hasOwn(aObj, 'contrast') ? { contrast: requireFinite(aObj.contrast, 'adjustments.contrast') } : {}),
      ...(Object.hasOwn(aObj, 'saturation') ? { saturation: requireFinite(aObj.saturation, 'adjustments.saturation') } : {}),
      ...(Object.hasOwn(aObj, 'temperature') ? { temperature: requireFinite(aObj.temperature, 'adjustments.temperature') } : {}),
      ...(Object.hasOwn(aObj, 'recolor') ? { recolor: requireString(aObj.recolor, 'adjustments.recolor') } : {}),
      ...(Object.hasOwn(aObj, 'artisticEffect') ? { artisticEffect: requireString(aObj.artisticEffect, 'adjustments.artisticEffect') } : {}),
    };
  }

  const effects = Object.hasOwn(obj, 'effects') ? readDrawingEffects(obj.effects) : undefined;

  return {
    kind: 'picture',
    id,
    name,
    mediaId: requireGuid(requireProperty(obj, 'mediaId'), 'drawing.mediaId'),
    ...(Object.hasOwn(obj, 'originalMediaId') ? { originalMediaId: requireGuid(obj.originalMediaId, 'drawing.originalMediaId') } : {}),
    placement,
    ...(Object.hasOwn(obj, 'inCell') ? { inCell: requireBool(obj.inCell, 'inCell') } : {}),
    ...(Object.hasOwn(obj, 'lockAspectRatio') ? { lockAspectRatio: requireBool(obj.lockAspectRatio, 'lockAspectRatio') } : {}),
    ...(crop !== undefined ? { crop } : {}),
    ...(border !== undefined ? { border } : {}),
    ...(adjustments !== undefined ? { adjustments } : {}),
    ...(effects !== undefined ? { effects } : {}),
    ...readDrawingCommonMetadata(obj),
  };
}

function readSheet(bytes: Uint8Array, expectedId: DocumentId, expectedName: string): SheetDocument {
  const rootObj = requireObject(parseStrictJson(readEntryText(bytes)), expectedId);
  rejectUnknown(
    rootObj,
    'sheetId', 'name', 'kind', 'cells', 'rows', 'columns', 'outline', 'filter', 'sortState', 'freeze', 'merges',
    'conditionalFormats', 'sparklineGroups', 'dataValidations', 'comments', 'hyperlinks', 'inkStrokes',
    'pageSetup', 'protection', 'protectedRanges', 'scenarios', 'scenarioCurrent', 'scenarioShow', 'defaultRowHeight', 'defaultColumnWidth', 'tabColor', 'hidden',
  );

  const id = requireGuid(requireProperty(rootObj, 'sheetId'), 'sheetId');
  if (id !== expectedId) {
    throw new PackageException(`Sheet file does not match id ${expectedId}.`);
  }
  const name = requireString(requireProperty(rootObj, 'name'), 'name');
  if (name !== expectedName) {
    throw new PackageException(`Sheet name '${name}' does not match the workbook list.`);
  }

  const cellsElement = requireProperty(rootObj, 'cells');
  if (!Array.isArray(cellsElement)) {
    throw new PackageException('cells must be an array.');
  }

  const rows = readDimensions(rootObj, 'rows');
  const columns = readDimensions(rootObj, 'columns');
  const styledRows = new Set(rows.filter(r => r.style !== undefined).map(r => r.index));
  const styledCols = new Set(columns.filter(c => c.style !== undefined).map(c => c.index));
  const cells = cellsElement.map(raw => readCell(raw, styledRows, styledCols));
  const merges = readMerges(rootObj);
  const frozenPanes = readFreeze(rootObj);
  const filter = readFilter(rootObj);
  const sortState = readSheetSortState(rootObj);
  const conditionalFormats = readConditionalFormats(rootObj);
  const sparklineGroups = readSparklineGroups(rootObj);
  const dataValidations = readDataValidations(rootObj);
  const comments = readComments(rootObj);
  const hyperlinks = readHyperlinks(rootObj);
  const inkStrokes = readInkStrokes(rootObj);
  const pageSetup = readPageSetup(rootObj);
  const protection = readSheetProtection(rootObj);
  const protectedRanges = readProtectedRanges(rootObj);
  const scenarios = Object.hasOwn(rootObj, 'scenarios') && Array.isArray(rootObj.scenarios)
    ? rootObj.scenarios as SheetDocument['scenarios']
    : undefined;
  const scenarioCurrent = typeof rootObj.scenarioCurrent === 'number' && Number.isInteger(rootObj.scenarioCurrent) && rootObj.scenarioCurrent >= 0
    ? rootObj.scenarioCurrent
    : undefined;
  const scenarioShow = typeof rootObj.scenarioShow === 'number' && Number.isInteger(rootObj.scenarioShow) && rootObj.scenarioShow >= 0
    ? rootObj.scenarioShow
    : undefined;
  const defaultRowHeight = Object.hasOwn(rootObj, 'defaultRowHeight') ? requireFinite(rootObj.defaultRowHeight, 'defaultRowHeight') : undefined;
  const defaultColumnWidth = Object.hasOwn(rootObj, 'defaultColumnWidth') ? requireFinite(rootObj.defaultColumnWidth, 'defaultColumnWidth') : undefined;
  const tabColor = Object.hasOwn(rootObj, 'tabColor') && rootObj.tabColor !== null ? requireString(rootObj.tabColor, 'tabColor') : undefined;
  const hidden = Object.hasOwn(rootObj, 'hidden') ? requireBool(rootObj.hidden, 'hidden') : false;
  let kind: SheetDocument['kind'];
  if (Object.hasOwn(rootObj, 'kind') && rootObj.kind !== null) {
    const rawKind = requireString(rootObj.kind, 'kind');
    if (rawKind !== 'worksheet' && rawKind !== 'chartsheet') {
      throw new PackageException(`Invalid sheet kind '${rawKind}'.`);
    }
    kind = rawKind;
  }
  let outline: SheetDocument['outline'];
  if (Object.hasOwn(rootObj, 'outline') && rootObj.outline !== null) {
    const oObj = requireObject(rootObj.outline, 'outline');
    rejectUnknown(oObj, 'summaryBelow', 'summaryRight');
    const summaryBelow = Object.hasOwn(oObj, 'summaryBelow') ? requireBool(oObj.summaryBelow, 'outline.summaryBelow') : undefined;
    const summaryRight = Object.hasOwn(oObj, 'summaryRight') ? requireBool(oObj.summaryRight, 'outline.summaryRight') : undefined;
    if (summaryBelow !== undefined || summaryRight !== undefined) {
      outline = {
        ...(summaryBelow !== undefined ? { summaryBelow } : {}),
        ...(summaryRight !== undefined ? { summaryRight } : {}),
      };
    }
  }

  return {
    id,
    name,
    ...(kind === 'chartsheet' ? { kind } : {}),
    cells,
    rows,
    columns,
    merges,
    frozenPanes,
    ...(outline !== undefined ? { outline } : {}),
    ...(hidden ? { hidden: true } : {}),
    ...(defaultRowHeight !== undefined ? { defaultRowHeight } : {}),
    ...(defaultColumnWidth !== undefined ? { defaultColumnWidth } : {}),
    ...(tabColor !== undefined ? { tabColor } : {}),
    ...(filter !== undefined ? { filter } : {}),
    ...(sortState !== undefined ? { sortState } : {}),
    ...(conditionalFormats !== undefined && conditionalFormats.length > 0 ? { conditionalFormats } : {}),
    ...(sparklineGroups !== undefined && sparklineGroups.length > 0 ? { sparklineGroups } : {}),
    ...(dataValidations !== undefined && dataValidations.length > 0 ? { dataValidations } : {}),
    ...(comments !== undefined && comments.length > 0 ? { comments } : {}),
    ...(hyperlinks !== undefined && hyperlinks.length > 0 ? { hyperlinks } : {}),
    ...(inkStrokes !== undefined && inkStrokes.length > 0 ? { inkStrokes } : {}),
    ...(pageSetup !== undefined ? { pageSetup } : {}),
    ...(protection !== undefined ? { protection } : {}),
    ...(protectedRanges !== undefined && protectedRanges.length > 0 ? { protectedRanges } : {}),
    ...(scenarios !== undefined && scenarios.length > 0 ? { scenarios } : {}),
    ...(scenarioCurrent !== undefined ? { scenarioCurrent } : {}),
    ...(scenarioShow !== undefined ? { scenarioShow } : {}),
  };
}

function readProtectionPassword(raw: unknown, label: string): ProtectionPassword {
  const obj = requireObject(raw, label);
  rejectUnknown(obj, 'algorithm', 'hash', 'salt', 'spinCount');
  const algorithm = requireString(requireProperty(obj, 'algorithm'), `${label}.algorithm`);
  if (algorithm !== 'SHA-512' && algorithm !== 'SHA-256' && algorithm !== 'legacy-xor') {
    throw new PackageException(`Invalid ${label}.algorithm.`);
  }
  const hash = requireString(requireProperty(obj, 'hash'), `${label}.hash`);
  const salt = Object.hasOwn(obj, 'salt') && obj.salt !== null
    ? requireString(obj.salt, `${label}.salt`)
    : undefined;
  const spinCount = Object.hasOwn(obj, 'spinCount') && obj.spinCount !== null
    ? requireInt(obj.spinCount, `${label}.spinCount`)
    : undefined;
  return {
    algorithm: algorithm as ProtectionHashAlgorithm,
    hash,
    ...(salt !== undefined ? { salt } : {}),
    ...(spinCount !== undefined ? { spinCount } : {}),
  };
}

function readThemeColorRef(raw: unknown, label: string): ThemeColorRef | undefined {
  if (raw === undefined || raw === null) return undefined;
  const obj = requireObject(raw, label);
  rejectUnknown(obj, 'slot', 'tint');
  const slot = requireString(requireProperty(obj, 'slot'), `${label}.slot`);
  if (!isThemeColorSlot(slot)) throw new PackageException(`Invalid theme color slot '${slot}'.`);
  const tint = Object.hasOwn(obj, 'tint') ? requireFinite(obj.tint, `${label}.tint`) : undefined;
  return tint !== undefined && tint !== 0 ? { slot, tint } : { slot };
}

function readThemeFontScheme(raw: unknown, label: string): ThemeFontScheme | undefined {
  if (raw === undefined || raw === null) return undefined;
  const val = requireString(raw, label);
  if (!isThemeFontScheme(val)) throw new PackageException(`Invalid theme font scheme '${val}'.`);
  return val;
}

function readWorkbookThemePackage(root: Record<string, unknown>): WorkbookTheme | undefined {
  if (!Object.hasOwn(root, 'theme') || root.theme === null) return undefined;
  const obj = requireObject(root.theme, 'workbook.theme');
  rejectUnknown(obj, 'name', 'colors', 'fonts', 'effects', 'effectsName');
  const name = requireString(requireProperty(obj, 'name'), 'workbook.theme.name');
  const cObj = requireObject(requireProperty(obj, 'colors'), 'workbook.theme.colors');
  const colorRecord: Record<string, string> = {
    name: requireString(requireProperty(cObj, 'name'), 'workbook.theme.colors.name'),
  };
  for (const slot of themeColorSlots) {
    colorRecord[slot] = requireString(requireProperty(cObj, slot), `workbook.theme.colors.${slot}`).toUpperCase();
  }
  const fObj = requireObject(requireProperty(obj, 'fonts'), 'workbook.theme.fonts');
  rejectUnknown(fObj, 'name', 'major', 'minor');
  const fonts = {
    name: requireString(requireProperty(fObj, 'name'), 'workbook.theme.fonts.name'),
    major: requireString(requireProperty(fObj, 'major'), 'workbook.theme.fonts.major'),
    minor: requireString(requireProperty(fObj, 'minor'), 'workbook.theme.fonts.minor'),
  };
  const effects = requireString(requireProperty(obj, 'effects'), 'workbook.theme.effects');
  if (!isThemeEffectPreset(effects)) throw new PackageException(`Invalid theme effects preset '${effects}'.`);
  const effectsName = Object.hasOwn(obj, 'effectsName')
    ? requireString(obj.effectsName, 'workbook.theme.effectsName')
    : undefined;
  return {
    name,
    colors: colorRecord as unknown as WorkbookThemeColors,
    fonts,
    effects,
    ...(effectsName !== undefined ? { effectsName } : {}),
  };
}

function readWorkbookProtection(root: Record<string, unknown>): WorkbookProtection | undefined {
  if (!Object.hasOwn(root, 'protection') || root.protection === null) return undefined;
  const obj = requireObject(root.protection, 'workbook.protection');
  rejectUnknown(obj, 'lockStructure', 'password');
  const lockStructure = requireBool(requireProperty(obj, 'lockStructure'), 'workbook.protection.lockStructure');
  if (!lockStructure) throw new PackageException('workbook.protection.lockStructure must be true.');
  const password = Object.hasOwn(obj, 'password') && obj.password !== null
    ? readProtectionPassword(obj.password, 'workbook.protection.password')
    : undefined;
  return {
    lockStructure: true,
    ...(password !== undefined ? { password } : {}),
  };
}

function readSheetProtection(root: Record<string, unknown>): SheetProtection | undefined {
  if (!Object.hasOwn(root, 'protection') || root.protection === null) return undefined;
  const obj = requireObject(root.protection, 'protection');
  rejectUnknown(obj, 'enabled', 'password', ...sheetPermissionKeys);
  const enabled = requireBool(requireProperty(obj, 'enabled'), 'protection.enabled');
  if (!enabled) throw new PackageException('protection.enabled must be true.');
  const password = Object.hasOwn(obj, 'password') && obj.password !== null
    ? readProtectionPassword(obj.password, 'protection.password')
    : undefined;
  const perms: Record<string, boolean> = {};
  for (const key of sheetPermissionKeys) {
    perms[key] = requireBool(requireProperty(obj, key), `protection.${key}`);
  }
  return {
    enabled: true,
    ...(password !== undefined ? { password } : {}),
    ...perms,
  } as SheetProtection;
}

function readProtectedRanges(root: Record<string, unknown>): ProtectedRange[] | undefined {
  if (!Object.hasOwn(root, 'protectedRanges') || root.protectedRanges === null) return undefined;
  if (!Array.isArray(root.protectedRanges)) throw new PackageException('protectedRanges must be an array.');
  if (root.protectedRanges.length > protectionLimits.maxProtectedRangesPerSheet) {
    throw new PackageException(`protectedRanges exceeds limit of ${protectionLimits.maxProtectedRangesPerSheet}.`);
  }
  const result: ProtectedRange[] = [];
  for (const raw of root.protectedRanges) {
    const obj = requireObject(raw, 'protectedRange');
    rejectUnknown(obj, 'id', 'title', 'sqref', 'password');
    const id = requireGuid(requireProperty(obj, 'id'), 'protectedRange.id');
    const title = requireString(requireProperty(obj, 'title'), 'protectedRange.title');
    const rawSqref = requireProperty(obj, 'sqref');
    if (!Array.isArray(rawSqref) || rawSqref.length === 0) {
      throw new PackageException('protectedRange.sqref must be a non-empty array.');
    }
    if (rawSqref.length > protectionLimits.maxAreasPerProtectedRange) {
      throw new PackageException(`protectedRange.sqref exceeds limit of ${protectionLimits.maxAreasPerProtectedRange}.`);
    }
    const sqref = rawSqref.map(item => readPivotExtent(item, 'protectedRange.sqref'));
    const password = Object.hasOwn(obj, 'password') && obj.password !== null
      ? readProtectionPassword(obj.password, 'protectedRange.password')
      : undefined;
    result.push({
      id,
      title,
      sqref,
      ...(password !== undefined ? { password } : {}),
    });
  }
  return result;
}

function readHeaderFooterSection(raw: unknown, label: string): HeaderFooterSection {
  const obj = requireObject(raw, label);
  rejectUnknown(obj, 'left', 'center', 'right');
  return {
    ...(Object.hasOwn(obj, 'left') ? { left: requireString(obj.left, `${label}.left`) } : {}),
    ...(Object.hasOwn(obj, 'center') ? { center: requireString(obj.center, `${label}.center`) } : {}),
    ...(Object.hasOwn(obj, 'right') ? { right: requireString(obj.right, `${label}.right`) } : {}),
  };
}

function readPageSetup(root: Record<string, unknown>): SheetPageSetup | undefined {
  if (!Object.hasOwn(root, 'pageSetup') || root.pageSetup === null) return undefined;
  const obj = requireObject(root.pageSetup, 'pageSetup');
  rejectUnknown(
    obj,
    'orientation', 'viewMode', 'zoomScale', 'showRowColHeaders', 'showFormulas', 'showGridlines', 'gridlineColor',
    'paperSize', 'margins', 'scaleMode', 'printQualityDpi', 'firstPageNumber',
    'printArea', 'printTitles', 'rowBreaks', 'colBreaks', 'headerFooter', 'sheetOptions',
  );
  let orientation: PageOrientation | undefined;
  if (Object.hasOwn(obj, 'orientation')) {
    const val = requireString(obj.orientation, 'pageSetup.orientation');
    if (val !== 'portrait' && val !== 'landscape') throw new PackageException('Invalid pageSetup.orientation.');
    orientation = val;
  }
  let viewMode: SheetPageSetup['viewMode'];
  if (Object.hasOwn(obj, 'viewMode')) {
    const val = requireString(obj.viewMode, 'pageSetup.viewMode');
    if (val !== 'normal' && val !== 'pageBreakPreview' && val !== 'pageLayout') {
      throw new PackageException('Invalid pageSetup.viewMode.');
    }
    viewMode = val;
  }
  const zoomScale = Object.hasOwn(obj, 'zoomScale')
    ? requireInt(obj.zoomScale, 'pageSetup.zoomScale')
    : undefined;
  const showRowColHeaders = Object.hasOwn(obj, 'showRowColHeaders')
    ? requireBool(obj.showRowColHeaders, 'pageSetup.showRowColHeaders')
    : undefined;
  const showFormulas = Object.hasOwn(obj, 'showFormulas')
    ? requireBool(obj.showFormulas, 'pageSetup.showFormulas')
    : undefined;
  const showGridlines = Object.hasOwn(obj, 'showGridlines')
    ? requireBool(obj.showGridlines, 'pageSetup.showGridlines')
    : undefined;
  const gridlineColor = Object.hasOwn(obj, 'gridlineColor')
    ? requireString(obj.gridlineColor, 'pageSetup.gridlineColor')
    : undefined;
  const paperSize = Object.hasOwn(obj, 'paperSize')
    ? requireString(obj.paperSize, 'pageSetup.paperSize') as PaperSizeCode
    : undefined;
  let margins: SheetPageSetup['margins'];
  if (Object.hasOwn(obj, 'margins')) {
    const m = requireObject(obj.margins, 'pageSetup.margins');
    rejectUnknown(m, 'top', 'bottom', 'left', 'right', 'header', 'footer');
    margins = {
      top: requireFinite(requireProperty(m, 'top'), 'pageSetup.margins.top'),
      bottom: requireFinite(requireProperty(m, 'bottom'), 'pageSetup.margins.bottom'),
      left: requireFinite(requireProperty(m, 'left'), 'pageSetup.margins.left'),
      right: requireFinite(requireProperty(m, 'right'), 'pageSetup.margins.right'),
      header: requireFinite(requireProperty(m, 'header'), 'pageSetup.margins.header'),
      footer: requireFinite(requireProperty(m, 'footer'), 'pageSetup.margins.footer'),
    };
  }
  let scaleMode: PageScaleMode | undefined;
  if (Object.hasOwn(obj, 'scaleMode')) {
    const s = requireObject(obj.scaleMode, 'pageSetup.scaleMode');
    const kind = requireString(requireProperty(s, 'kind'), 'pageSetup.scaleMode.kind');
    if (kind === 'percent') {
      rejectUnknown(s, 'kind', 'percent');
      scaleMode = { kind: 'percent', percent: requireInt(requireProperty(s, 'percent'), 'pageSetup.scaleMode.percent') };
    } else if (kind === 'fitTo') {
      rejectUnknown(s, 'kind', 'width', 'height');
      scaleMode = {
        kind: 'fitTo',
        width: requireInt(requireProperty(s, 'width'), 'pageSetup.scaleMode.width'),
        height: requireInt(requireProperty(s, 'height'), 'pageSetup.scaleMode.height'),
      };
    } else {
      throw new PackageException('Invalid pageSetup.scaleMode.kind.');
    }
  }
  const printQualityDpi = Object.hasOwn(obj, 'printQualityDpi')
    ? requireInt(obj.printQualityDpi, 'pageSetup.printQualityDpi')
    : undefined;
  const firstPageNumber = Object.hasOwn(obj, 'firstPageNumber')
    ? requireInt(obj.firstPageNumber, 'pageSetup.firstPageNumber')
    : undefined;
  let printArea: CellExtent | undefined;
  if (Object.hasOwn(obj, 'printArea')) {
    const pa = requireObject(obj.printArea, 'pageSetup.printArea');
    rejectUnknown(pa, 'row', 'column', 'rows', 'columns');
    printArea = {
      row: requireInt(requireProperty(pa, 'row'), 'pageSetup.printArea.row'),
      column: requireInt(requireProperty(pa, 'column'), 'pageSetup.printArea.column'),
      rows: requireInt(requireProperty(pa, 'rows'), 'pageSetup.printArea.rows'),
      columns: requireInt(requireProperty(pa, 'columns'), 'pageSetup.printArea.columns'),
    };
  }
  let printTitles: PrintTitles | undefined;
  if (Object.hasOwn(obj, 'printTitles')) {
    const pt = requireObject(obj.printTitles, 'pageSetup.printTitles');
    rejectUnknown(pt, 'repeatRows', 'repeatColumns');
    let repeatRows: PrintTitles['repeatRows'];
    if (Object.hasOwn(pt, 'repeatRows')) {
      const rr = requireObject(pt.repeatRows, 'pageSetup.printTitles.repeatRows');
      rejectUnknown(rr, 'start', 'end');
      repeatRows = {
        start: requireInt(requireProperty(rr, 'start'), 'pageSetup.printTitles.repeatRows.start'),
        end: requireInt(requireProperty(rr, 'end'), 'pageSetup.printTitles.repeatRows.end'),
      };
    }
    let repeatColumns: PrintTitles['repeatColumns'];
    if (Object.hasOwn(pt, 'repeatColumns')) {
      const rc = requireObject(pt.repeatColumns, 'pageSetup.printTitles.repeatColumns');
      rejectUnknown(rc, 'start', 'end');
      repeatColumns = {
        start: requireInt(requireProperty(rc, 'start'), 'pageSetup.printTitles.repeatColumns.start'),
        end: requireInt(requireProperty(rc, 'end'), 'pageSetup.printTitles.repeatColumns.end'),
      };
    }
    printTitles = {
      ...(repeatRows ? { repeatRows } : {}),
      ...(repeatColumns ? { repeatColumns } : {}),
    };
  }
  let rowBreaks: readonly number[] | undefined;
  if (Object.hasOwn(obj, 'rowBreaks')) {
    if (!Array.isArray(obj.rowBreaks)) throw new PackageException('pageSetup.rowBreaks must be an array.');
    rowBreaks = obj.rowBreaks.map((item, idx) => requireInt(item, `pageSetup.rowBreaks[${idx}]`));
  }
  let colBreaks: readonly number[] | undefined;
  if (Object.hasOwn(obj, 'colBreaks')) {
    if (!Array.isArray(obj.colBreaks)) throw new PackageException('pageSetup.colBreaks must be an array.');
    colBreaks = obj.colBreaks.map((item, idx) => requireInt(item, `pageSetup.colBreaks[${idx}]`));
  }
  let headerFooter: PageHeaderFooter | undefined;
  if (Object.hasOwn(obj, 'headerFooter')) {
    const hf = requireObject(obj.headerFooter, 'pageSetup.headerFooter');
    rejectUnknown(
      hf,
      'differentOddEven', 'differentFirst', 'scaleWithDoc', 'alignWithMargins',
      'oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter',
    );
    headerFooter = {
      ...(Object.hasOwn(hf, 'differentOddEven') ? { differentOddEven: requireBool(hf.differentOddEven, 'pageSetup.headerFooter.differentOddEven') } : {}),
      ...(Object.hasOwn(hf, 'differentFirst') ? { differentFirst: requireBool(hf.differentFirst, 'pageSetup.headerFooter.differentFirst') } : {}),
      ...(Object.hasOwn(hf, 'scaleWithDoc') ? { scaleWithDoc: requireBool(hf.scaleWithDoc, 'pageSetup.headerFooter.scaleWithDoc') } : {}),
      ...(Object.hasOwn(hf, 'alignWithMargins') ? { alignWithMargins: requireBool(hf.alignWithMargins, 'pageSetup.headerFooter.alignWithMargins') } : {}),
      ...(Object.hasOwn(hf, 'oddHeader') ? { oddHeader: readHeaderFooterSection(hf.oddHeader, 'pageSetup.headerFooter.oddHeader') } : {}),
      ...(Object.hasOwn(hf, 'oddFooter') ? { oddFooter: readHeaderFooterSection(hf.oddFooter, 'pageSetup.headerFooter.oddFooter') } : {}),
      ...(Object.hasOwn(hf, 'evenHeader') ? { evenHeader: readHeaderFooterSection(hf.evenHeader, 'pageSetup.headerFooter.evenHeader') } : {}),
      ...(Object.hasOwn(hf, 'evenFooter') ? { evenFooter: readHeaderFooterSection(hf.evenFooter, 'pageSetup.headerFooter.evenFooter') } : {}),
      ...(Object.hasOwn(hf, 'firstHeader') ? { firstHeader: readHeaderFooterSection(hf.firstHeader, 'pageSetup.headerFooter.firstHeader') } : {}),
      ...(Object.hasOwn(hf, 'firstFooter') ? { firstFooter: readHeaderFooterSection(hf.firstFooter, 'pageSetup.headerFooter.firstFooter') } : {}),
    };
  }
  let sheetOptions: PageSheetOptions | undefined;
  if (Object.hasOwn(obj, 'sheetOptions')) {
    const so = requireObject(obj.sheetOptions, 'pageSetup.sheetOptions');
    rejectUnknown(
      so,
      'printGridlines', 'printHeadings', 'centerHorizontally', 'centerVertically',
      'pageOrder', 'blackAndWhite', 'draftQuality', 'printComments', 'cellErrorsAs',
    );
    let pageOrder: PageOrder | undefined;
    if (Object.hasOwn(so, 'pageOrder')) {
      const po = requireString(so.pageOrder, 'pageSetup.sheetOptions.pageOrder');
      if (po !== 'downThenOver' && po !== 'overThenDown') throw new PackageException('Invalid pageSetup.sheetOptions.pageOrder.');
      pageOrder = po;
    }
    let printComments: PageSheetOptions['printComments'];
    if (Object.hasOwn(so, 'printComments')) {
      const pc = requireString(so.printComments, 'pageSetup.sheetOptions.printComments');
      if (pc !== 'none' && pc !== 'atEnd' && pc !== 'asDisplayed') {
        throw new PackageException('Invalid pageSetup.sheetOptions.printComments.');
      }
      printComments = pc;
    }
    let cellErrorsAs: PageSheetOptions['cellErrorsAs'];
    if (Object.hasOwn(so, 'cellErrorsAs')) {
      const ce = requireString(so.cellErrorsAs, 'pageSetup.sheetOptions.cellErrorsAs');
      if (ce !== 'displayed' && ce !== 'blank' && ce !== 'dash' && ce !== 'na') {
        throw new PackageException('Invalid pageSetup.sheetOptions.cellErrorsAs.');
      }
      cellErrorsAs = ce;
    }
    sheetOptions = {
      ...(Object.hasOwn(so, 'printGridlines') ? { printGridlines: requireBool(so.printGridlines, 'pageSetup.sheetOptions.printGridlines') } : {}),
      ...(Object.hasOwn(so, 'printHeadings') ? { printHeadings: requireBool(so.printHeadings, 'pageSetup.sheetOptions.printHeadings') } : {}),
      ...(Object.hasOwn(so, 'centerHorizontally') ? { centerHorizontally: requireBool(so.centerHorizontally, 'pageSetup.sheetOptions.centerHorizontally') } : {}),
      ...(Object.hasOwn(so, 'centerVertically') ? { centerVertically: requireBool(so.centerVertically, 'pageSetup.sheetOptions.centerVertically') } : {}),
      ...(pageOrder !== undefined ? { pageOrder } : {}),
      ...(Object.hasOwn(so, 'blackAndWhite') ? { blackAndWhite: requireBool(so.blackAndWhite, 'pageSetup.sheetOptions.blackAndWhite') } : {}),
      ...(Object.hasOwn(so, 'draftQuality') ? { draftQuality: requireBool(so.draftQuality, 'pageSetup.sheetOptions.draftQuality') } : {}),
      ...(printComments !== undefined ? { printComments } : {}),
      ...(cellErrorsAs !== undefined ? { cellErrorsAs } : {}),
    };
  }
  return {
    ...(orientation ? { orientation } : {}),
    ...(viewMode ? { viewMode } : {}),
    ...(zoomScale !== undefined ? { zoomScale } : {}),
    ...(showRowColHeaders !== undefined ? { showRowColHeaders } : {}),
    ...(showFormulas !== undefined ? { showFormulas } : {}),
    ...(showGridlines !== undefined ? { showGridlines } : {}),
    ...(gridlineColor !== undefined ? { gridlineColor } : {}),
    ...(paperSize ? { paperSize } : {}),
    ...(margins ? { margins } : {}),
    ...(scaleMode ? { scaleMode } : {}),
    ...(printQualityDpi !== undefined ? { printQualityDpi } : {}),
    ...(firstPageNumber !== undefined ? { firstPageNumber } : {}),
    ...(printArea ? { printArea } : {}),
    ...(printTitles ? { printTitles } : {}),
    ...(rowBreaks ? { rowBreaks } : {}),
    ...(colBreaks ? { colBreaks } : {}),
    ...(headerFooter ? { headerFooter } : {}),
    ...(sheetOptions ? { sheetOptions } : {}),
  };
}

function readMerges(root: Record<string, unknown>): readonly CellExtent[] {
  if (!Object.hasOwn(root, 'merges')) return [];
  const val = root.merges;
  if (!Array.isArray(val)) {
    throw new PackageException('merges must be an array.');
  }
  return val.map(item => {
    const obj = requireObject(item, 'merge');
    rejectUnknown(obj, 'Row', 'Column', 'Rows', 'Columns');
    return {
      row: requireInt(requireProperty(obj, 'Row'), 'Row'),
      column: requireInt(requireProperty(obj, 'Column'), 'Column'),
      rows: requireInt(requireProperty(obj, 'Rows'), 'Rows'),
      columns: requireInt(requireProperty(obj, 'Columns'), 'Columns'),
    };
  });
}

function readDimensions(root: Record<string, unknown>, key: string): readonly AxisDimension[] {
  if (!Object.hasOwn(root, key)) return [];
  const val = root[key];
  if (!Array.isArray(val)) {
    throw new PackageException('Dimensions must be an array.');
  }
  return val.map(item => {
    const obj = requireObject(item, key);
    rejectUnknown(obj, 'index', 'size', 'hidden', 'style', 'outlineLevel', 'collapsed');
    const size = Object.hasOwn(obj, 'size') ? requireFinite(obj.size, 'size') : undefined;
    const style = Object.hasOwn(obj, 'style') && obj.style !== null ? readStyle(requireObject(obj.style, 'style'), true) : undefined;
    const outlineLevel = Object.hasOwn(obj, 'outlineLevel') ? requireInt(obj.outlineLevel, 'outlineLevel') : undefined;
    const collapsed = Object.hasOwn(obj, 'collapsed') ? requireBool(obj.collapsed, 'collapsed') : false;
    return {
      index: requireInt(requireProperty(obj, 'index'), 'index'),
      ...(size !== undefined ? { size } : {}),
      hidden: Object.hasOwn(obj, 'hidden') ? requireBool(obj.hidden, 'hidden') : false,
      ...(style !== undefined ? { style } : {}),
      ...(outlineLevel !== undefined ? { outlineLevel } : {}),
      ...(collapsed ? { collapsed: true } : {}),
    };
  });
}

function readFreeze(root: Record<string, unknown>): FrozenPanes {
  if (!Object.hasOwn(root, 'freeze')) return { rows: 0, columns: 0 };
  const val = root.freeze;
  if (typeof val === 'string') {
    if (val === 'topRow') return { rows: 1, columns: 0 };
    if (val === 'firstColumn') return { rows: 0, columns: 1 };
    throw new PackageException(`Freeze setting '${val}' is not supported.`);
  }
  const obj = requireObject(val, 'freeze');
  rejectUnknown(obj, 'rows', 'columns');
  const rows = requireInt(requireProperty(obj, 'rows'), 'rows');
  const columns = requireInt(requireProperty(obj, 'columns'), 'columns');
  if (rows < 0 || rows >= documentLimits.rows || columns < 0 || columns >= documentLimits.columns || (rows === 0 && columns === 0)) {
    throw new PackageException('Frozen pane boundaries are invalid.');
  }
  return { rows, columns };
}

const filterOps = new Set<FilterComparisonOp>([
  'eq', 'neq', 'gt', 'gte', 'lt', 'lte', 'beginsWith', 'endsWith', 'contains', 'notContains',
]);

function readFilterClause(raw: unknown, label: string): FilterClause {
  const obj = requireObject(raw, label);
  rejectUnknown(obj, 'op', 'value');
  const op = requireString(requireProperty(obj, 'op'), `${label}.op`) as FilterComparisonOp;
  if (!filterOps.has(op)) throw new PackageException(`Invalid filter operator in ${label}.`);
  const value = requireProperty(obj, 'value');
  if (typeof value !== 'string' && !(typeof value === 'number' && Number.isFinite(value))) {
    throw new PackageException(`Filter value must be a string or finite number in ${label}.`);
  }
  return { op, value };
}

function readFilterCondition(raw: unknown): FilterCondition {
  const obj = requireObject(raw, 'filter.condition');
  const kind = requireString(requireProperty(obj, 'kind'), 'filter.condition.kind');
  switch (kind) {
    case 'custom': {
      rejectUnknown(obj, 'kind', 'logic', 'first', 'second');
      const logic = requireString(requireProperty(obj, 'logic'), 'filter.condition.logic');
      if (logic !== 'and' && logic !== 'or') throw new PackageException('Filter logic must be and/or.');
      const first = readFilterClause(requireProperty(obj, 'first'), 'filter.condition.first');
      const second = Object.hasOwn(obj, 'second') && obj.second !== undefined
        ? readFilterClause(obj.second, 'filter.condition.second')
        : undefined;
      return { kind: 'custom', logic, first, ...(second !== undefined ? { second } : {}) };
    }
    case 'top10': {
      rejectUnknown(obj, 'kind', 'top', 'percent', 'count');
      const top = requireProperty(obj, 'top');
      const percent = requireProperty(obj, 'percent');
      const count = requireInt(requireProperty(obj, 'count'), 'filter.condition.count');
      if (typeof top !== 'boolean' || typeof percent !== 'boolean' || count < 1 || count > 500) {
        throw new PackageException('Invalid top10 filter condition.');
      }
      return { kind: 'top10', top, percent, count };
    }
    case 'average': {
      rejectUnknown(obj, 'kind', 'above');
      const above = requireProperty(obj, 'above');
      if (typeof above !== 'boolean') throw new PackageException('Invalid average filter condition.');
      return { kind: 'average', above };
    }
    case 'color': {
      rejectUnknown(obj, 'kind', 'target', 'rgb');
      const target = requireString(requireProperty(obj, 'target'), 'filter.condition.target');
      const rgb = requireString(requireProperty(obj, 'rgb'), 'filter.condition.rgb');
      if ((target !== 'fill' && target !== 'font') || (rgb !== '' && !/^[0-9A-F]{6}$/u.test(rgb))) {
        throw new PackageException('Invalid color filter condition.');
      }
      return { kind: 'color', target, rgb };
    }
    default:
      throw new PackageException(`Unsupported filter condition kind: ${kind}.`);
  }
}

const validSortOn = new Set<SortOn>(['values', 'cellColor', 'fontColor', 'icon']);

function readSortLevels(raw: unknown): SortLevel[] {
  if (!Array.isArray(raw) || raw.length === 0 || raw.length > 64) {
    throw new PackageException('Sort levels must be a non-empty array.');
  }
  return raw.map((item, idx) => {
    const obj = requireObject(item, `filter.sortLevels[${idx}]`);
    rejectUnknown(obj, 'column', 'on', 'ascending', 'color', 'icon', 'customList');
    const column = requireInt(requireProperty(obj, 'column'), 'column');
    const on = requireString(requireProperty(obj, 'on'), 'on') as SortOn;
    if (!validSortOn.has(on)) throw new PackageException(`Invalid sort mode: ${on}.`);
    const ascending = requireProperty(obj, 'ascending');
    if (typeof ascending !== 'boolean') throw new PackageException('Sort direction must be a boolean.');
    const color = Object.hasOwn(obj, 'color') && obj.color !== undefined ? requireString(obj.color, 'color') : undefined;
    const icon = Object.hasOwn(obj, 'icon') && obj.icon !== undefined ? requireString(obj.icon, 'icon') : undefined;
    let customList: string[] | undefined;
    if (Object.hasOwn(obj, 'customList') && obj.customList !== undefined) {
      if (!Array.isArray(obj.customList)) throw new PackageException('Custom sort list must be an array.');
      customList = obj.customList.map(entry => requireString(entry, 'customList'));
    }
    return {
      column,
      on,
      ascending,
      ...(color !== undefined ? { color } : {}),
      ...(icon !== undefined ? { icon } : {}),
      ...(customList !== undefined ? { customList } : {}),
    };
  });
}

function readFilter(root: Record<string, unknown>): SheetFilter | undefined {
  if (!Object.hasOwn(root, 'filter')) return undefined;
  const val = root.filter;
  if (val === null || val === undefined) return undefined;
  const filter = requireObject(val, 'filter');
  rejectUnknown(filter, 'row', 'column', 'rows', 'columns', 'criteria', 'sort', 'sortLevels');

  const row = requireInt(requireProperty(filter, 'row'), 'row');
  const column = requireInt(requireProperty(filter, 'column'), 'column');
  const rows = requireInt(requireProperty(filter, 'rows'), 'rows');
  const columns = requireInt(requireProperty(filter, 'columns'), 'columns');

  let sort: { column: number; ascending: boolean } | undefined;
  if (Object.hasOwn(filter, 'sort') && filter.sort !== null && filter.sort !== undefined) {
    const order = requireObject(filter.sort, 'sort');
    rejectUnknown(order, 'column', 'ascending');
    const ascProp = requireProperty(order, 'ascending');
    if (typeof ascProp !== 'boolean') {
      throw new PackageException('Sort direction must be a boolean.');
    }
    sort = {
      column: requireInt(requireProperty(order, 'column'), 'column'),
      ascending: ascProp,
    };
  }
  const sortLevels = Object.hasOwn(filter, 'sortLevels') && filter.sortLevels !== null && filter.sortLevels !== undefined
    ? readSortLevels(filter.sortLevels)
    : undefined;

  const criteriaElement = requireProperty(filter, 'criteria');
  if (!Array.isArray(criteriaElement)) {
    throw new PackageException('Filter criteria must be an array.');
  }

  const criteria: FilterCriterion[] = [];
  for (const item of criteriaElement) {
    const criterion = requireObject(item, 'criterion');
    rejectUnknown(criterion, 'column', 'allowed', 'condition');
    const col = requireInt(requireProperty(criterion, 'column'), 'column');
    let allowed: string[] | undefined;
    if (Object.hasOwn(criterion, 'allowed') && criterion.allowed !== undefined) {
      if (!Array.isArray(criterion.allowed)) {
        throw new PackageException('Filter values must be an array.');
      }
      allowed = criterion.allowed.map(entry => requireString(entry, 'allowed'));
    }
    const condition = Object.hasOwn(criterion, 'condition') && criterion.condition !== undefined
      ? readFilterCondition(criterion.condition)
      : undefined;
    if (allowed === undefined && condition === undefined) {
      throw new PackageException('Filter criterion must include allowed values or a condition.');
    }
    criteria.push({
      column: col,
      ...(allowed !== undefined ? { allowed } : {}),
      ...(condition !== undefined ? { condition } : {}),
    });
  }

  return {
    row, column, rows, columns, criteria,
    ...(sort ? { sort } : {}),
    ...(sortLevels ? { sortLevels } : {}),
  };
}

function readSheetSortState(root: Record<string, unknown>): SheetSortState | undefined {
  if (!Object.hasOwn(root, 'sortState')) return undefined;
  const val = root.sortState;
  if (val === null || val === undefined) return undefined;
  const obj = requireObject(val, 'sortState');
  rejectUnknown(obj, 'range', 'header', 'caseSensitive', 'levels');
  const rangeObj = requireObject(requireProperty(obj, 'range'), 'sortState.range');
  rejectUnknown(rangeObj, 'row', 'column', 'rows', 'columns');
  const range: CellExtent = {
    row: requireInt(requireProperty(rangeObj, 'row'), 'row'),
    column: requireInt(requireProperty(rangeObj, 'column'), 'column'),
    rows: requireInt(requireProperty(rangeObj, 'rows'), 'rows'),
    columns: requireInt(requireProperty(rangeObj, 'columns'), 'columns'),
  };
  const header = requireBool(requireProperty(obj, 'header'), 'sortState.header');
  const caseSensitive = requireBool(requireProperty(obj, 'caseSensitive'), 'sortState.caseSensitive');
  const levels = readSortLevels(requireProperty(obj, 'levels'));
  return { range, header, caseSensitive, levels };
}

function serializeSortLevels(levels: readonly SortLevel[]) {
  return levels.map(level => ({
    column: level.column,
    on: level.on,
    ascending: level.ascending,
    ...(level.color !== undefined ? { color: level.color } : {}),
    ...(level.icon !== undefined ? { icon: level.icon } : {}),
    ...(level.customList !== undefined ? { customList: level.customList } : {}),
  }));
}

function readCell(item: unknown, styledRows?: ReadonlySet<number>, styledCols?: ReadonlySet<number>): CellDocument {
  const cell = requireObject(item, 'cell');
  rejectUnknown(cell, 'id', 'row', 'column', 'content', 'style', 'richText', 'cache', 'requiresExternalCalculation', 'spillOwner', 'spillKind', 'spillExtent');

  const id = requireGuid(requireProperty(cell, 'id'), 'id');
  const row = requireInt(requireProperty(cell, 'row'), 'row');
  const column = requireInt(requireProperty(cell, 'column'), 'column');

  const contentElement = requireObject(requireProperty(cell, 'content'), 'content');
  const kind = requireString(requireProperty(contentElement, 'kind'), 'kind');

  let content: CellDocument['content'];
  switch (kind) {
    case 'python': {
      rejectUnknown(contentElement, 'kind', 'block');
      const block = readPython(requireProperty(contentElement, 'block'));
      content = { kind: 'python', blockId: block.id, source: block.source, block };
      break;
    }
    case 'blank': {
      rejectUnknown(contentElement, 'kind');
      content = { kind: 'blank' };
      break;
    }
    case 'number': {
      rejectUnknown(contentElement, 'kind', 'value');
      content = { kind: 'number', value: requireFinite(requireProperty(contentElement, 'value'), 'value') };
      break;
    }
    case 'text': {
      rejectUnknown(contentElement, 'kind', 'value');
      content = { kind: 'text', value: requireString(requireProperty(contentElement, 'value'), 'value') };
      break;
    }
    case 'boolean': {
      rejectUnknown(contentElement, 'kind', 'value');
      content = { kind: 'boolean', value: requireBool(requireProperty(contentElement, 'value'), 'value') };
      break;
    }
    case 'formula': {
      rejectUnknown(contentElement, 'kind', 'source', 'arrayExtent');
      const source = requireString(requireProperty(contentElement, 'source'), 'source');
      let arrayExtent: { readonly rows: number; readonly columns: number } | undefined;
      if (Object.hasOwn(contentElement, 'arrayExtent') && contentElement.arrayExtent !== null) {
        const ext = requireObject(contentElement.arrayExtent, 'arrayExtent');
        rejectUnknown(ext, 'rows', 'columns');
        const rows = requireInt(requireProperty(ext, 'rows'), 'arrayExtent.rows');
        const columns = requireInt(requireProperty(ext, 'columns'), 'arrayExtent.columns');
        if (rows < 1 || columns < 1 || rows * columns > 100_000) {
          throw new PackageException('Invalid arrayExtent.');
        }
        arrayExtent = { rows, columns };
      }
      content = arrayExtent ? { kind: 'formula', source, arrayExtent } : { kind: 'formula', source };
      break;
    }
    default:
      throw new PackageException(`Unexpected content kind '${kind}'.`);
  }

  let style: CellStyle | undefined;
  if (Object.hasOwn(cell, 'style') && cell.style !== null) {
    const preserveEmpty = (styledRows?.has(row) ?? false) || (styledCols?.has(column) ?? false);
    style = readStyle(requireObject(cell.style, 'style'), preserveEmpty);
  }

  let cache: CellCache | undefined;
  if (Object.hasOwn(cell, 'cache') && cell.cache !== null) {
    cache = readCache(requireObject(cell.cache, 'cache'));
  }

  const requiresExternalCalculation = Object.hasOwn(cell, 'requiresExternalCalculation')
    ? requireBool(cell.requiresExternalCalculation, 'requiresExternalCalculation')
    : undefined;

  const spillOwner = Object.hasOwn(cell, 'spillOwner') && cell.spillOwner !== null
    ? requireGuid(cell.spillOwner, 'spillOwner')
    : undefined;

  let spillKind: CellDocument['spillKind'];
  if (Object.hasOwn(cell, 'spillKind') && cell.spillKind !== null) {
    const rawKind = requireString(cell.spillKind, 'spillKind');
    if (rawKind !== 'python' && rawKind !== 'formula' && rawKind !== 'pivot') {
      throw new PackageException(`Invalid spillKind '${rawKind}'.`);
    }
    spillKind = rawKind;
  }

  let spillExtent: CellDocument['spillExtent'];
  if (Object.hasOwn(cell, 'spillExtent') && cell.spillExtent !== null) {
    const ext = requireObject(cell.spillExtent, 'spillExtent');
    rejectUnknown(ext, 'rows', 'columns');
    const rows = requireInt(requireProperty(ext, 'rows'), 'rows');
    const columns = requireInt(requireProperty(ext, 'columns'), 'columns');
    if (rows < 1 || columns < 1 || rows > documentLimits.rows || columns > documentLimits.columns || rows * columns > 100_000) {
      throw new PackageException('Invalid spillExtent.');
    }
    spillExtent = { rows, columns };
  }

  let richText: CellTextRun[] | undefined;
  if (Object.hasOwn(cell, 'richText') && cell.richText !== null) {
    if (!Array.isArray(cell.richText) || cell.richText.length < 1 || cell.richText.length > richTextLimits.maxRunsPerCell) {
      throw new PackageException('Invalid cell richText array.');
    }
    richText = cell.richText.map(rawRun => {
      const runObj = requireObject(rawRun, 'richText run');
      rejectUnknown(runObj, 'text', 'style');
      const runText = requireString(requireProperty(runObj, 'text'), 'richText.text');
      let runStyle: CellRunStyle | undefined;
      if (Object.hasOwn(runObj, 'style') && runObj.style !== null) {
        const sObj = requireObject(runObj.style, 'richText.style');
        rejectUnknown(sObj, ...cellRunStyleKeys);
        const parsedStyle: Record<string, unknown> = {};
        if (Object.hasOwn(sObj, 'fontFamily')) parsedStyle.fontFamily = requireString(sObj.fontFamily, 'richText.style.fontFamily');
        if (Object.hasOwn(sObj, 'fontSize')) parsedStyle.fontSize = requireFinite(sObj.fontSize, 'richText.style.fontSize');
        if (Object.hasOwn(sObj, 'bold')) parsedStyle.bold = requireBool(sObj.bold, 'richText.style.bold');
        if (Object.hasOwn(sObj, 'italic')) parsedStyle.italic = requireBool(sObj.italic, 'richText.style.italic');
        if (Object.hasOwn(sObj, 'underline')) parsedStyle.underline = requireBool(sObj.underline, 'richText.style.underline');
        if (Object.hasOwn(sObj, 'doubleUnderline')) parsedStyle.doubleUnderline = requireBool(sObj.doubleUnderline, 'richText.style.doubleUnderline');
        if (Object.hasOwn(sObj, 'underlineKind')) parsedStyle.underlineKind = requireString(sObj.underlineKind, 'richText.style.underlineKind');
        if (Object.hasOwn(sObj, 'strikethrough')) parsedStyle.strikethrough = requireBool(sObj.strikethrough, 'richText.style.strikethrough');
        if (Object.hasOwn(sObj, 'textRgb')) parsedStyle.textRgb = requireString(sObj.textRgb, 'richText.style.textRgb').toUpperCase();
        if (Object.hasOwn(sObj, 'textTheme')) {
          const ref = readThemeColorRef(sObj.textTheme, 'richText.style.textTheme');
          if (ref) parsedStyle.textTheme = ref;
        }
        if (Object.hasOwn(sObj, 'fontScheme')) {
          const scheme = readThemeFontScheme(sObj.fontScheme, 'richText.style.fontScheme');
          if (scheme) parsedStyle.fontScheme = scheme;
        }
        if (Object.hasOwn(sObj, 'script')) parsedStyle.script = requireString(sObj.script, 'richText.style.script');
        if (Object.keys(parsedStyle).length > 0) runStyle = parsedStyle as CellRunStyle;
      }
      return {
        text: runText,
        ...(runStyle !== undefined ? { style: runStyle } : {}),
      };
    });
  }

  return {
    id,
    row,
    column,
    content,
    ...(style !== undefined ? { style } : {}),
    ...(richText !== undefined ? { richText } : {}),
    ...(cache ? { cache } : {}),
    ...(requiresExternalCalculation ? { requiresExternalCalculation: true } : {}),
    ...(spillOwner ? { spillOwner } : {}),
    ...(spillKind ? { spillKind } : {}),
    ...(spillExtent ? { spillExtent } : {}),
  };
}

function readStyle(obj: Record<string, unknown>, preserveEmpty = false): CellStyle | undefined {
  rejectUnknown(
    obj,
    'bold', 'numberFormat', 'fill', 'fillTheme', 'fontFamily', 'fontScheme', 'fontSize', 'italic', 'underline',
    'textRgb', 'textTheme', 'borders', 'alignment', 'wrap', 'doubleUnderline', 'verticalAlignment',
    'strikethrough', 'script', 'underlineKind', 'fillDetails', 'borderDetails',
    'textRotation', 'indent', 'shrinkToFit', 'readingOrder', 'justifyLastLine', 'locked', 'hidden', 'quotePrefix',
  );

  const bold = Object.hasOwn(obj, 'bold') ? requireBool(obj.bold, 'bold') : false;
  const numberFormat = Object.hasOwn(obj, 'numberFormat') ? requireString(obj.numberFormat, 'numberFormat') : undefined;
  const fill = Object.hasOwn(obj, 'fill') ? requireString(obj.fill, 'fill').toUpperCase() : undefined;
  const fillTheme = Object.hasOwn(obj, 'fillTheme') ? readThemeColorRef(obj.fillTheme, 'fillTheme') : undefined;
  const fontFamily = Object.hasOwn(obj, 'fontFamily') ? requireString(obj.fontFamily, 'fontFamily') : undefined;
  const fontScheme = Object.hasOwn(obj, 'fontScheme') ? readThemeFontScheme(obj.fontScheme, 'fontScheme') : undefined;
  const fontSize = Object.hasOwn(obj, 'fontSize') ? requireFinite(obj.fontSize, 'fontSize') : undefined;
  const italic = Object.hasOwn(obj, 'italic') ? requireBool(obj.italic, 'italic') : false;
  const underline = Object.hasOwn(obj, 'underline') ? requireBool(obj.underline, 'underline') : false;
  const textRgb = Object.hasOwn(obj, 'textRgb') ? requireString(obj.textRgb, 'textRgb') : undefined;
  const textTheme = Object.hasOwn(obj, 'textTheme') ? readThemeColorRef(obj.textTheme, 'textTheme') : undefined;
  const borders = Object.hasOwn(obj, 'borders') ? requireString(obj.borders, 'borders') : undefined;
  const alignment = Object.hasOwn(obj, 'alignment') ? requireString(obj.alignment, 'alignment') : undefined;
  const wrap = Object.hasOwn(obj, 'wrap') ? requireBool(obj.wrap, 'wrap') : false;
  const doubleUnderline = Object.hasOwn(obj, 'doubleUnderline') ? requireBool(obj.doubleUnderline, 'doubleUnderline') : false;
  const verticalAlignment = Object.hasOwn(obj, 'verticalAlignment') ? requireString(obj.verticalAlignment, 'verticalAlignment') : undefined;
  const strikethrough = Object.hasOwn(obj, 'strikethrough') ? requireBool(obj.strikethrough, 'strikethrough') : false;
  const script = Object.hasOwn(obj, 'script') ? requireString(obj.script, 'script') : undefined;
  const underlineKind = Object.hasOwn(obj, 'underlineKind') ? requireString(obj.underlineKind, 'underlineKind') : undefined;

  let fillDetails: CellFill | undefined;
  if (Object.hasOwn(obj, 'fillDetails') && obj.fillDetails !== null) {
    fillDetails = readFillDetails(requireObject(obj.fillDetails, 'fillDetails'));
  }

  let borderDetails: CellStyle['borderDetails'] | undefined;
  if (Object.hasOwn(obj, 'borderDetails') && obj.borderDetails !== null) {
    borderDetails = readBorderDetails(requireObject(obj.borderDetails, 'borderDetails'));
  }

  function parseIntegerProp(key: string): number {
    if (!Object.hasOwn(obj, key)) return 0;
    const val = obj[key];
    if (typeof val === 'number' && Number.isInteger(val)) return val;
    throw new PackageException('Invalid alignment integer.');
  }

  const textRotation = parseIntegerProp('textRotation');
  const indent = parseIntegerProp('indent');
  const shrinkToFit = Object.hasOwn(obj, 'shrinkToFit') ? requireBool(obj.shrinkToFit, 'shrinkToFit') : false;
  const readingOrder = Object.hasOwn(obj, 'readingOrder') ? requireString(obj.readingOrder, 'readingOrder') : undefined;
  const justifyLastLine = Object.hasOwn(obj, 'justifyLastLine') ? requireBool(obj.justifyLastLine, 'justifyLastLine') : false;
  const hasLocked = Object.hasOwn(obj, 'locked') && obj.locked !== null;
  const locked = hasLocked ? requireBool(obj.locked, 'locked') : undefined;
  const hasHidden = Object.hasOwn(obj, 'hidden') && obj.hidden !== null;
  const hidden = hasHidden ? requireBool(obj.hidden, 'hidden') : undefined;
  const quotePrefix = Object.hasOwn(obj, 'quotePrefix') ? requireBool(obj.quotePrefix, 'quotePrefix') : false;

  const result: CellStyle = {
    ...(bold ? { bold: true } : {}),
    ...(numberFormat ? { numberFormat } : {}),
    ...(fill ? { fillRgb: fill } : {}),
    ...(fillTheme ? { fillTheme } : {}),
    ...(fontFamily ? { fontFamily } : {}),
    ...(fontScheme ? { fontScheme } : {}),
    ...(fontSize !== undefined ? { fontSize } : {}),
    ...(italic ? { italic: true } : {}),
    ...(underline ? { underline: true } : {}),
    ...(textRgb ? { textRgb } : {}),
    ...(textTheme ? { textTheme } : {}),
    ...(borders ? { borders } : {}),
    ...(alignment ? { alignment } : {}),
    ...(wrap ? { wrap: true } : {}),
    ...(doubleUnderline ? { doubleUnderline: true } : {}),
    ...(verticalAlignment ? { verticalAlignment } : {}),
    ...(strikethrough ? { strikethrough: true } : {}),
    ...(script ? { script } : {}),
    ...(underlineKind ? { underlineKind } : {}),
    ...(fillDetails ? { fillDetails } : {}),
    ...(borderDetails ? { borderDetails } : {}),
    ...(textRotation !== 0 ? { textRotation } : {}),
    ...(indent !== 0 ? { indent } : {}),
    ...(shrinkToFit ? { shrinkToFit: true } : {}),
    ...(readingOrder ? { readingOrder } : {}),
    ...(justifyLastLine ? { justifyLastLine: true } : {}),
    ...(locked !== undefined ? { locked } : {}),
    ...(hidden !== undefined ? { hidden } : {}),
    ...(quotePrefix ? { quotePrefix: true } : {}),
  };

  return Object.keys(result).length > 0 || preserveEmpty ? result : undefined;
}

function readBorderDetails(obj: Record<string, unknown>): CellStyle['borderDetails'] {
  rejectUnknown(obj, 'Top', 'Right', 'Bottom', 'Left', 'DiagonalUp', 'DiagonalDown');
  const res: Record<string, CellBorder> = {};
  const mapping: Record<string, 'top' | 'right' | 'bottom' | 'left' | 'diagonalUp' | 'diagonalDown'> = {
    Top: 'top', Right: 'right', Bottom: 'bottom', Left: 'left', DiagonalUp: 'diagonalUp', DiagonalDown: 'diagonalDown',
  };

  for (const [pascalKey, edgeVal] of Object.entries(obj)) {
    if (edgeVal === null || edgeVal === undefined) continue;
    const edgeObj = requireObject(edgeVal, 'border edge');
    rejectUnknown(edgeObj, 'Style', 'Rgb', 'ColorTheme');
    const style = requireString(requireProperty(edgeObj, 'Style'), 'Style');
    const rgb = Object.hasOwn(edgeObj, 'Rgb') && edgeObj.Rgb !== null ? requireString(edgeObj.Rgb, 'Rgb') : undefined;
    const colorTheme = Object.hasOwn(edgeObj, 'ColorTheme') && edgeObj.ColorTheme !== null
      ? readThemeColorRef(edgeObj.ColorTheme, 'ColorTheme')
      : undefined;
    res[mapping[pascalKey]!] = { style, ...(rgb ? { rgb } : {}), ...(colorTheme ? { colorTheme } : {}) };
  }
  return res;
}

function readFillDetails(obj: Record<string, unknown>): CellFill {
  rejectUnknown(obj, 'Pattern', 'PatternRgb', 'GradientRgb', 'Shading', 'Variant');
  const patternRgb = Object.hasOwn(obj, 'PatternRgb') && obj.PatternRgb !== null ? requireString(obj.PatternRgb, 'PatternRgb') : undefined;
  const gradientRgb = Object.hasOwn(obj, 'GradientRgb') && obj.GradientRgb !== null ? requireString(obj.GradientRgb, 'GradientRgb') : undefined;
  const shading = Object.hasOwn(obj, 'Shading') && obj.Shading !== null ? requireString(obj.Shading, 'Shading') : undefined;
  const variant = Object.hasOwn(obj, 'Variant') && obj.Variant !== null ? requireInt(obj.Variant, 'Variant') : undefined;
  return {
    pattern: Object.hasOwn(obj, 'Pattern') ? requireString(obj.Pattern, 'Pattern') : 'none',
    ...(patternRgb !== undefined ? { patternRgb } : {}),
    ...(gradientRgb !== undefined ? { gradientRgb } : {}),
    ...(shading !== undefined ? { shading } : {}),
    ...(variant !== undefined ? { variant } : {}),
  };
}

function readCache(obj: Record<string, unknown>): CellCache {
  rejectUnknown(obj, 'kind', 'value');
  const kind = requireString(requireProperty(obj, 'kind'), 'kind');
  const val = requireProperty(obj, 'value');

  switch (kind) {
    case 'number':
      return { kind: 'number', value: requireFinite(val, 'value') };
    case 'text':
      return { kind: 'text', value: requireString(val, 'value') };
    case 'boolean':
      return { kind: 'boolean', value: requireBool(val, 'value') };
    case 'error': {
      const err = requireString(val, 'value');
      return { kind: 'error', value: err as typeof formulaErrors[number] };
    }
    default:
      throw new PackageException(`Unexpected cache kind '${kind}'.`);
  }
}

function readPython(raw: unknown): PythonBlock {
  const obj = requireObject(raw, 'Python block');
  rejectUnknown(
    obj,
    'Id', 'Source', 'Bindings', 'LastValue', 'HasResult', 'InputFingerprint',
    'RuntimeFingerprint', 'Status', 'Error', 'LastTable', 'SpillActive',
    'LastFigure', 'Placements',
  );

  const id = requireGuid(requireProperty(obj, 'Id'), 'Id');
  const source = requireString(requireProperty(obj, 'Source'), 'Source');

  const bindingsElement = requireProperty(obj, 'Bindings');
  if (!Array.isArray(bindingsElement)) {
    throw new PackageException('Invalid Python block: Bindings must be an array.');
  }

  const bindings: PythonBinding[] = [];
  for (const b of bindingsElement) {
    const bObj = requireObject(b, 'PythonBinding');
    rejectUnknown(bObj, 'Name', 'Reference');
    bindings.push({
      name: requireString(requireProperty(bObj, 'Name'), 'Name'),
      reference: requireString(requireProperty(bObj, 'Reference'), 'Reference'),
    });
  }

  let lastValue: CellCache | null = null;
  if (Object.hasOwn(obj, 'LastValue') && obj.LastValue !== null) {
    const lvObj = requireObject(obj.LastValue, 'LastValue');
    rejectUnknown(lvObj, 'Kind', 'Text');
    const lvKind = requireString(requireProperty(lvObj, 'Kind'), 'Kind');
    const lvText = requireString(requireProperty(lvObj, 'Text'), 'Text');
    lastValue = parseSerializedCache(lvKind, lvText, true);
  }

  let lastTable: PythonTable | null = null;
  if (Object.hasOwn(obj, 'LastTable') && obj.LastTable !== null) {
    const ltObj = requireObject(obj.LastTable, 'LastTable');
    rejectUnknown(ltObj, 'Rows', 'Columns', 'Cells', 'Notices');
    const tRows = requireInt(requireProperty(ltObj, 'Rows'), 'Rows');
    const tCols = requireInt(requireProperty(ltObj, 'Columns'), 'Columns');
    const cellsVal = requireProperty(ltObj, 'Cells');
    if (!Array.isArray(cellsVal)) throw new PackageException('Invalid Python block: Table Cells must be an array.');
    const noticesVal = requireProperty(ltObj, 'Notices');
    if (!Array.isArray(noticesVal)) throw new PackageException('Invalid Python block: Table Notices must be an array.');

    const cells: (CellCache | null)[] = cellsVal.map(item => {
      if (item === null) return null;
      const cObj = requireObject(item, 'Table cell cache');
      rejectUnknown(cObj, 'Kind', 'Text');
      return parseSerializedCache(requireString(requireProperty(cObj, 'Kind'), 'Kind'), requireString(requireProperty(cObj, 'Text'), 'Text'), true);
    });

    const notices = noticesVal.map(n => requireString(n, 'Notice'));
    lastTable = { rows: tRows, columns: tCols, cells, notices };
  }

  let lastFigure: PythonFigure | null = null;
  if (Object.hasOwn(obj, 'LastFigure') && obj.LastFigure !== null) {
    const lfObj = requireObject(obj.LastFigure, 'LastFigure');
    rejectUnknown(lfObj, 'PngBase64', 'Width', 'Height');
    lastFigure = {
      pngBase64: requireString(requireProperty(lfObj, 'PngBase64'), 'PngBase64'),
      width: requireInt(requireProperty(lfObj, 'Width'), 'Width'),
      height: requireInt(requireProperty(lfObj, 'Height'), 'Height'),
    };
  }

  let placements: FigurePlacement[] = [];
  if (Object.hasOwn(obj, 'Placements') && obj.Placements !== null) {
    if (!Array.isArray(obj.Placements)) throw new PackageException('Invalid Python block: Placements must be an array.');
    placements = obj.Placements.map(item => {
      const pObj = requireObject(item, 'FigurePlacement');
      rejectUnknown(pObj, 'Id', 'SheetId', 'Row', 'Column', 'Rows', 'Columns', 'OffsetX', 'OffsetY', 'Width', 'Height', 'RenderedFigure', 'RenderedSourceId');
      let renderedFig: PythonFigure | null = null;
      if (Object.hasOwn(pObj, 'RenderedFigure') && pObj.RenderedFigure !== null) {
        const rfObj = requireObject(pObj.RenderedFigure, 'RenderedFigure');
        rejectUnknown(rfObj, 'PngBase64', 'Width', 'Height');
        renderedFig = {
          pngBase64: requireString(requireProperty(rfObj, 'PngBase64'), 'PngBase64'),
          width: requireInt(requireProperty(rfObj, 'Width'), 'Width'),
          height: requireInt(requireProperty(rfObj, 'Height'), 'Height'),
        };
      }
      return {
        id: requireGuid(requireProperty(pObj, 'Id'), 'Id'),
        sheetId: requireGuid(requireProperty(pObj, 'SheetId'), 'SheetId'),
        row: requireInt(requireProperty(pObj, 'Row'), 'Row'),
        column: requireInt(requireProperty(pObj, 'Column'), 'Column'),
        rows: requireInt(requireProperty(pObj, 'Rows'), 'Rows'),
        columns: requireInt(requireProperty(pObj, 'Columns'), 'Columns'),
        offsetX: Object.hasOwn(pObj, 'OffsetX') ? requireFinite(pObj.OffsetX, 'OffsetX') : 0,
        offsetY: Object.hasOwn(pObj, 'OffsetY') ? requireFinite(pObj.OffsetY, 'OffsetY') : 0,
        width: Object.hasOwn(pObj, 'Width') ? requireFinite(pObj.Width, 'Width') : 0,
        height: Object.hasOwn(pObj, 'Height') ? requireFinite(pObj.Height, 'Height') : 0,
        renderedFigure: renderedFig,
        renderedSourceId: Object.hasOwn(pObj, 'RenderedSourceId') && pObj.RenderedSourceId !== null ? requireString(pObj.RenderedSourceId, 'RenderedSourceId') : null,
      };
    });
  }

  return {
    id,
    source,
    bindings,
    lastValue,
    hasResult: Object.hasOwn(obj, 'HasResult') ? requireBool(obj.HasResult, 'HasResult') : false,
    inputFingerprint: Object.hasOwn(obj, 'InputFingerprint') && obj.InputFingerprint !== null ? requireString(obj.InputFingerprint, 'InputFingerprint') : null,
    runtimeFingerprint: Object.hasOwn(obj, 'RuntimeFingerprint') && obj.RuntimeFingerprint !== null ? requireString(obj.RuntimeFingerprint, 'RuntimeFingerprint') : null,
    status: Object.hasOwn(obj, 'Status') ? requireString(obj.Status, 'Status') : 'never',
    error: Object.hasOwn(obj, 'Error') && obj.Error !== null ? requireString(obj.Error, 'Error') : null,
    lastTable,
    spillActive: Object.hasOwn(obj, 'SpillActive') ? requireBool(obj.SpillActive, 'SpillActive') : false,
    lastFigure,
    placements,
  };
}

function parseSerializedCache(kind: string, text: string, preserveNumberText = false): CellCache {
  switch (kind) {
    case 'number': {
      if (!/^[\t\n\v\f\r ]*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?[\t\n\v\f\r ]*$/u.test(text)) {
        throw new PackageException('Invalid table number.');
      }
      const num = Number(text);
      if (!Number.isFinite(num)) throw new PackageException('Invalid table number.');
      return { kind: 'number', value: num, ...(preserveNumberText ? { serializedText: text } : {}) };
    }
    case 'boolean': {
      if (text !== 'true' && text !== 'false') throw new PackageException('Invalid table boolean.');
      return { kind: 'boolean', value: text === 'true' };
    }
    case 'text':
      return { kind: 'text', value: text };
    case 'error':
      return { kind: 'error', value: text as typeof formulaErrors[number] };
    default:
      throw new PackageException(`Unsupported table value.`);
  }
}

function serializeCache(cache: CellCache): { Kind: string; Text: string } {
  switch (cache.kind) {
    case 'number':
      return {
        Kind: 'number',
        Text: cache.serializedText !== undefined && Number(cache.serializedText) === cache.value
          ? cache.serializedText
          : String(cache.value),
      };
    case 'boolean':
      return { Kind: 'boolean', Text: cache.value ? 'true' : 'false' };
    case 'text':
      return { Kind: 'text', Text: cache.value };
    case 'error':
      return { Kind: 'error', Text: cache.value };
  }
}

function normalizeAxisDimensionsForComparison(doc: WorkbookDocument): WorkbookDocument {
  return {
    ...doc,
    names: doc.names.map(n => ({ ...n, isTable: Boolean(n.isTable) })),
    sheets: doc.sheets.map(sheet => ({
      ...sheet,
      rows: sheet.rows.map(r => ({ ...r, hidden: r.hidden ?? false })),
      columns: sheet.columns.map(c => ({ ...c, hidden: c.hidden ?? false })),
    })),
  };
}

export async function saveNativePackage(document: WorkbookDocument, request?: SaveRequest): Promise<Blob> {
  const owned = ownDto(document);
  validateWorkbook(owned);
  await validateNativeFigurePayloads(owned);

  const limits = { ...defaultPackageLimits, ...request?.limits };
  if (request?.fault === SaveFault.DuringWrite) {
    throw new Error('Injected write failure.');
  }

  const writer = new ZipWriter(new BlobWriter('application/zip'), {
    useWebWorkers: false,
    zip64: false,
    level: request?.compressionLevel ?? 1,
  });

  try {
    const manifestJson = JSON.stringify({
      formatVersion: owned.formatVersion,
      workbookId: owned.id,
      dateSystem: owned.dateSystem,
    });
    await writer.add('manifest.json', new TextReader(manifestJson));

    const workbookObj: Record<string, unknown> = {
      workbookId: owned.id,
    };
    if (owned.names && owned.names.length > 0) {
      workbookObj.names = owned.names.map(name => ({
        Id: name.id,
        Name: name.name,
        Area: {
          SheetId: name.area.sheetId,
          Row: name.area.row,
          Column: name.area.column,
          Rows: name.area.rows,
          Columns: name.area.columns,
          ...(name.area.invalid ? { IsInvalid: true } : {}),
        },
        ...(name.formula !== undefined ? { Formula: name.formula } : {}),
        ...(name.scopeSheetId !== undefined ? { ScopeSheetId: name.scopeSheetId } : {}),
        ...(name.comment !== undefined ? { Comment: name.comment } : {}),
        ...(name.isTable ? { IsTable: true } : {}),
        ...(name.design ? {
          Design: {
            Style: name.design.style,
            HeaderRow: name.design.headerRow,
            TotalRow: name.design.totalRow,
            ...(name.design.firstColumn ? { FirstColumn: true } : {}),
            ...(name.design.lastColumn ? { LastColumn: true } : {}),
            ...(name.design.bandedRows !== undefined ? { BandedRows: name.design.bandedRows } : {}),
            ...(name.design.bandedColumns ? { BandedColumns: true } : {}),
            ...(name.design.filterButton !== undefined ? { FilterButton: name.design.filterButton } : {}),
          },
        } : {}),
        ...(name.headerLabels !== undefined ? { HeaderLabels: name.headerLabels } : {}),
      }));
    }
    if (owned.slicers && owned.slicers.length > 0) {
      workbookObj.slicers = owned.slicers;
    }
    if (owned.timelines && owned.timelines.length > 0) {
      workbookObj.timelines = owned.timelines;
    }
    if (owned.pivots && owned.pivots.length > 0) {
      workbookObj.pivots = owned.pivots.map(pivot => {
        if (!pivot.formatOverrides) return pivot;
        const serializedOverrides: Record<string, Record<string, unknown>> = {};
        for (const [k, st] of Object.entries(pivot.formatOverrides)) {
          serializedOverrides[k] = serializeStyle(st);
        }
        return { ...pivot, formatOverrides: serializedOverrides };
      });
    }
    if (owned.charts && owned.charts.length > 0) {
      workbookObj.charts = owned.charts;
    }
    if (owned.media && owned.media.length > 0) {
      const mediaMetadata: Record<string, unknown>[] = [];
      for (const asset of owned.media) {
        const ext = extensionForMime(asset.mimeType);
        const path = `media/${asset.id}.${ext}`;
        const bytes = decodeBase64Bytes(
          asset.dataBase64,
          asset.mimeType === 'image/svg+xml' ? mediaLimits.maxSvgBytes : mediaLimits.maxBytes,
        );
        await writer.add(path, new Uint8ArrayReader(bytes));
        mediaMetadata.push({
          id: asset.id,
          mimeType: asset.mimeType,
          width: asset.width,
          height: asset.height,
          ...(asset.fileName !== undefined ? { fileName: asset.fileName } : {}),
          path,
        });
      }
      workbookObj.media = mediaMetadata;
    }
    if (owned.drawings && owned.drawings.length > 0) {
      workbookObj.drawings = owned.drawings;
    }
    if (owned.protection) {
      workbookObj.protection = owned.protection;
    }
    if (owned.theme) {
      workbookObj.theme = owned.theme;
    }
    if (owned.customTableStyles && owned.customTableStyles.length > 0) {
      workbookObj.customTableStyles = owned.customTableStyles;
    }
    if (owned.customPivotStyles && owned.customPivotStyles.length > 0) {
      workbookObj.customPivotStyles = owned.customPivotStyles;
    }
    if (owned.customCellStyles && owned.customCellStyles.length > 0) {
      workbookObj.customCellStyles = owned.customCellStyles;
    }
    if (owned.customSlicerStyles && owned.customSlicerStyles.length > 0) {
      workbookObj.customSlicerStyles = owned.customSlicerStyles;
    }
    if (owned.customTimelineStyles && owned.customTimelineStyles.length > 0) {
      workbookObj.customTimelineStyles = owned.customTimelineStyles;
    }
    if (owned.defaultTableStyle !== undefined) {
      workbookObj.defaultTableStyle = owned.defaultTableStyle;
    }
    if (owned.defaultPivotStyle !== undefined) {
      workbookObj.defaultPivotStyle = owned.defaultPivotStyle;
    }
    if (owned.defaultSlicerStyle !== undefined) {
      workbookObj.defaultSlicerStyle = owned.defaultSlicerStyle;
    }
    if (owned.defaultTimelineStyle !== undefined) {
      workbookObj.defaultTimelineStyle = owned.defaultTimelineStyle;
    }
    if (owned.defaultShapeStyle !== undefined) {
      workbookObj.defaultShapeStyle = owned.defaultShapeStyle;
    }
    if (owned.defaultFontFamily !== undefined) {
      workbookObj.defaultFontFamily = owned.defaultFontFamily;
    }
    if (owned.defaultFontSize !== undefined) {
      workbookObj.defaultFontSize = owned.defaultFontSize;
    }
    if (owned.calculationMode !== undefined) {
      workbookObj.calculationMode = owned.calculationMode;
    }
    workbookObj.sheets = owned.sheets.map(sheet => ({
      id: sheet.id,
      name: sheet.name,
    }));
    await writer.add('workbook.json', new TextReader(JSON.stringify(workbookObj)));

    for (const sheet of owned.sheets) {
      const sheetObj: Record<string, unknown> = {
        sheetId: sheet.id,
        name: sheet.name,
        cells: sheet.cells.map(serializeCell),
      };

      if (sheet.hidden) sheetObj.hidden = true;

      if (sheet.merges && sheet.merges.length > 0) {
        sheetObj.merges = sheet.merges.map(m => ({
          Row: m.row,
          Column: m.column,
          Rows: m.rows,
          Columns: m.columns,
        }));
      }

      if (sheet.rows && sheet.rows.length > 0) {
        sheetObj.rows = sheet.rows.map(r => ({
          index: r.index,
          ...(r.size !== undefined ? { size: r.size } : {}),
          hidden: r.hidden ?? false,
          ...(r.style !== undefined ? { style: serializeStyle(r.style) } : {}),
          ...(r.outlineLevel !== undefined ? { outlineLevel: r.outlineLevel } : {}),
          ...(r.collapsed ? { collapsed: true } : {}),
        }));
      }

      if (sheet.columns && sheet.columns.length > 0) {
        sheetObj.columns = sheet.columns.map(c => ({
          index: c.index,
          ...(c.size !== undefined ? { size: c.size } : {}),
          hidden: c.hidden ?? false,
          ...(c.style !== undefined ? { style: serializeStyle(c.style) } : {}),
          ...(c.outlineLevel !== undefined ? { outlineLevel: c.outlineLevel } : {}),
          ...(c.collapsed ? { collapsed: true } : {}),
        }));
      }

      if (sheet.outline) {
        sheetObj.outline = {
          ...(sheet.outline.summaryBelow !== undefined ? { summaryBelow: sheet.outline.summaryBelow } : {}),
          ...(sheet.outline.summaryRight !== undefined ? { summaryRight: sheet.outline.summaryRight } : {}),
        };
      }

      if (sheet.frozenPanes.rows === 1 && sheet.frozenPanes.columns === 0) {
        sheetObj.freeze = 'topRow';
      } else if (sheet.frozenPanes.rows === 0 && sheet.frozenPanes.columns === 1) {
        sheetObj.freeze = 'firstColumn';
      } else if (sheet.frozenPanes.rows > 0 || sheet.frozenPanes.columns > 0) {
        sheetObj.freeze = {
          rows: sheet.frozenPanes.rows,
          columns: sheet.frozenPanes.columns,
        };
      }

      if (sheet.filter) {
        sheetObj.filter = {
          row: sheet.filter.row,
          column: sheet.filter.column,
          rows: sheet.filter.rows,
          columns: sheet.filter.columns,
          ...(sheet.filter.sort ? {
            sort: {
              column: sheet.filter.sort.column,
              ascending: sheet.filter.sort.ascending,
            },
          } : {}),
          ...(sheet.filter.sortLevels?.length ? {
            sortLevels: serializeSortLevels(sheet.filter.sortLevels),
          } : {}),
          criteria: sheet.filter.criteria.map(c => ({
            column: c.column,
            ...(c.allowed !== undefined ? { allowed: c.allowed } : {}),
            ...(c.condition !== undefined ? { condition: c.condition } : {}),
          })),
        };
      }

      if (sheet.sortState) {
        sheetObj.sortState = {
          range: {
            row: sheet.sortState.range.row,
            column: sheet.sortState.range.column,
            rows: sheet.sortState.range.rows,
            columns: sheet.sortState.range.columns,
          },
          header: sheet.sortState.header,
          caseSensitive: sheet.sortState.caseSensitive,
          levels: serializeSortLevels(sheet.sortState.levels),
        };
      }

      if (sheet.conditionalFormats && sheet.conditionalFormats.length > 0) {
        sheetObj.conditionalFormats = sheet.conditionalFormats.map(serializeConditionalFormatRule);
      }

      if (sheet.sparklineGroups && sheet.sparklineGroups.length > 0) {
        sheetObj.sparklineGroups = sheet.sparklineGroups.map(serializeSparklineGroup);
      }

      if (sheet.dataValidations && sheet.dataValidations.length > 0) {
        sheetObj.dataValidations = sheet.dataValidations.map(serializeDataValidationRule);
      }

      if (sheet.comments && sheet.comments.length > 0) {
        sheetObj.comments = sheet.comments.map(serializeComment);
      }

      if (sheet.hyperlinks && sheet.hyperlinks.length > 0) {
        sheetObj.hyperlinks = sheet.hyperlinks.map(serializeHyperlink);
      }

      if (sheet.inkStrokes && sheet.inkStrokes.length > 0) {
        sheetObj.inkStrokes = sheet.inkStrokes.map(serializeInkStroke);
      }

      if (sheet.pageSetup) {
        sheetObj.pageSetup = sheet.pageSetup;
      }

      if (sheet.protection) {
        sheetObj.protection = sheet.protection;
      }

      if (sheet.protectedRanges && sheet.protectedRanges.length > 0) {
        sheetObj.protectedRanges = sheet.protectedRanges;
      }
      if (sheet.scenarios && sheet.scenarios.length > 0) {
        sheetObj.scenarios = sheet.scenarios;
      }
      if (sheet.scenarioCurrent !== undefined) {
        sheetObj.scenarioCurrent = sheet.scenarioCurrent;
      }
      if (sheet.scenarioShow !== undefined) {
        sheetObj.scenarioShow = sheet.scenarioShow;
      }

      if (sheet.defaultRowHeight !== undefined) {
        sheetObj.defaultRowHeight = sheet.defaultRowHeight;
      }
      if (sheet.defaultColumnWidth !== undefined) {
        sheetObj.defaultColumnWidth = sheet.defaultColumnWidth;
      }
      if (sheet.tabColor !== undefined) {
        sheetObj.tabColor = sheet.tabColor;
      }
      if (sheet.kind === 'chartsheet') {
        sheetObj.kind = 'chartsheet';
      }

      await writer.add(`sheets/${sheet.id}.json`, new TextReader(JSON.stringify(sheetObj)));
    }
  } catch (err) {
    await writer.close().catch(() => {});
    throw err;
  }

  const blob = await writer.close();

  // Verification step
  if (request?.verify !== false) {
    const loaded = await loadNativePackage(blob, limits);
    const expected = normalizeAxisDimensionsForComparison(owned);
    if (!equalDto(expected, loaded)) {
      throw new PackageException(`Saved package did not match the document at ${firstDtoDifference(expected, loaded) ?? 'an unknown field'}.`);
    }
  }

  request?.beforeReplace?.();
  if (request?.fault === SaveFault.BeforeReplace) {
    throw new Error('Injected replace failure.');
  }

  return blob;
}

function serializeStyle(s: CellStyle): Record<string, unknown> {
  return {
    bold: s.bold ?? false,
    ...(s.numberFormat !== undefined ? { numberFormat: s.numberFormat } : {}),
    ...(s.fillRgb !== undefined ? { fill: s.fillRgb } : {}),
    ...(s.fillTheme !== undefined ? { fillTheme: s.fillTheme } : {}),
    ...(s.fontFamily !== undefined ? { fontFamily: s.fontFamily } : {}),
    ...(s.fontScheme !== undefined ? { fontScheme: s.fontScheme } : {}),
    ...(s.fontSize !== undefined ? { fontSize: s.fontSize } : {}),
    italic: s.italic ?? false,
    underline: s.underline ?? false,
    ...(s.textRgb !== undefined ? { textRgb: s.textRgb } : {}),
    ...(s.textTheme !== undefined ? { textTheme: s.textTheme } : {}),
    ...(s.borders !== undefined ? { borders: s.borders } : {}),
    ...(s.verticalAlignment !== undefined ? { verticalAlignment: s.verticalAlignment } : {}),
    ...(s.alignment !== undefined ? { alignment: s.alignment } : {}),
    wrap: s.wrap ?? false,
    ...(s.textRotation !== undefined && s.textRotation !== 0 ? { textRotation: s.textRotation } : {}),
    ...(s.indent !== undefined && s.indent !== 0 ? { indent: s.indent } : {}),
    ...(s.shrinkToFit ? { shrinkToFit: true } : {}),
    ...(s.readingOrder !== undefined ? { readingOrder: s.readingOrder } : {}),
    ...(s.justifyLastLine ? { justifyLastLine: true } : {}),
    ...(s.locked !== undefined ? { locked: s.locked } : {}),
    ...(s.hidden !== undefined ? { hidden: s.hidden } : {}),
    ...(s.quotePrefix ? { quotePrefix: true } : {}),
    ...(s.strikethrough ? { strikethrough: true } : {}),
    ...(s.script !== undefined ? { script: s.script } : {}),
    ...(s.underlineKind !== undefined ? { underlineKind: s.underlineKind } : {}),
    ...(s.borderDetails ? {
      borderDetails: {
        ...(s.borderDetails.top ? { Top: { Style: s.borderDetails.top.style, ...(s.borderDetails.top.rgb ? { Rgb: s.borderDetails.top.rgb } : {}), ...(s.borderDetails.top.colorTheme ? { ColorTheme: s.borderDetails.top.colorTheme } : {}) } } : {}),
        ...(s.borderDetails.right ? { Right: { Style: s.borderDetails.right.style, ...(s.borderDetails.right.rgb ? { Rgb: s.borderDetails.right.rgb } : {}), ...(s.borderDetails.right.colorTheme ? { ColorTheme: s.borderDetails.right.colorTheme } : {}) } } : {}),
        ...(s.borderDetails.bottom ? { Bottom: { Style: s.borderDetails.bottom.style, ...(s.borderDetails.bottom.rgb ? { Rgb: s.borderDetails.bottom.rgb } : {}), ...(s.borderDetails.bottom.colorTheme ? { ColorTheme: s.borderDetails.bottom.colorTheme } : {}) } } : {}),
        ...(s.borderDetails.left ? { Left: { Style: s.borderDetails.left.style, ...(s.borderDetails.left.rgb ? { Rgb: s.borderDetails.left.rgb } : {}), ...(s.borderDetails.left.colorTheme ? { ColorTheme: s.borderDetails.left.colorTheme } : {}) } } : {}),
        ...(s.borderDetails.diagonalUp ? { DiagonalUp: { Style: s.borderDetails.diagonalUp.style, ...(s.borderDetails.diagonalUp.rgb ? { Rgb: s.borderDetails.diagonalUp.rgb } : {}), ...(s.borderDetails.diagonalUp.colorTheme ? { ColorTheme: s.borderDetails.diagonalUp.colorTheme } : {}) } } : {}),
        ...(s.borderDetails.diagonalDown ? { DiagonalDown: { Style: s.borderDetails.diagonalDown.style, ...(s.borderDetails.diagonalDown.rgb ? { Rgb: s.borderDetails.diagonalDown.rgb } : {}), ...(s.borderDetails.diagonalDown.colorTheme ? { ColorTheme: s.borderDetails.diagonalDown.colorTheme } : {}) } } : {}),
      },
    } : {}),
    ...(s.fillDetails ? {
      fillDetails: {
        Pattern: s.fillDetails.pattern,
        ...(s.fillDetails.patternRgb ? { PatternRgb: s.fillDetails.patternRgb } : {}),
        ...(s.fillDetails.gradientRgb ? { GradientRgb: s.fillDetails.gradientRgb } : {}),
        ...(s.fillDetails.shading ? { Shading: s.fillDetails.shading } : {}),
        ...(s.fillDetails.variant !== undefined ? { Variant: s.fillDetails.variant } : {}),
      },
    } : {}),
    ...(s.doubleUnderline ? { doubleUnderline: true } : {}),
  };
}

function serializeCell(cell: CellDocument): Record<string, unknown> {
  const obj: Record<string, unknown> = {
    id: cell.id,
    row: cell.row,
    column: cell.column,
  };

  if (cell.spillOwner !== undefined) {
    obj.spillOwner = cell.spillOwner;
  }
  if (cell.spillKind !== undefined) {
    obj.spillKind = cell.spillKind;
  }
  if (cell.spillExtent !== undefined) {
    obj.spillExtent = { rows: cell.spillExtent.rows, columns: cell.spillExtent.columns };
  }

  const content: Record<string, unknown> = { kind: cell.content.kind };
  switch (cell.content.kind) {
    case 'python': {
      const blk = cell.content.block ?? {
        id: cell.content.blockId,
        source: cell.content.source,
        bindings: [],
        status: 'never',
        hasResult: false,
        spillActive: false,
        placements: [],
      };
      content.block = {
        Id: blk.id,
        Source: blk.source,
        Bindings: blk.bindings.map(b => ({ Name: b.name, Reference: b.reference })),
        LastValue: blk.lastValue ? serializeCache(blk.lastValue) : null,
        HasResult: blk.hasResult ?? false,
        InputFingerprint: blk.inputFingerprint ?? null,
        RuntimeFingerprint: blk.runtimeFingerprint ?? null,
        Status: blk.status ?? 'never',
        Error: blk.error ?? null,
        LastTable: blk.lastTable ? {
          Rows: blk.lastTable.rows,
          Columns: blk.lastTable.columns,
          Cells: blk.lastTable.cells.map(c => c ? serializeCache(c) : null),
          Notices: blk.lastTable.notices,
        } : null,
        SpillActive: blk.spillActive ?? false,
        LastFigure: blk.lastFigure ? {
          PngBase64: blk.lastFigure.pngBase64,
          Width: blk.lastFigure.width,
          Height: blk.lastFigure.height,
        } : null,
        Placements: (blk.placements ?? []).map(p => ({
          Id: p.id,
          SheetId: p.sheetId,
          Row: p.row,
          Column: p.column,
          Rows: p.rows,
          Columns: p.columns,
          OffsetX: p.offsetX ?? 0,
          OffsetY: p.offsetY ?? 0,
          Width: p.width ?? 0,
          Height: p.height ?? 0,
          RenderedFigure: p.renderedFigure ? {
            PngBase64: p.renderedFigure.pngBase64,
            Width: p.renderedFigure.width,
            Height: p.renderedFigure.height,
          } : null,
          RenderedSourceId: p.renderedSourceId ?? null,
        })),
      };
      break;
    }
    case 'number':
    case 'text':
    case 'boolean':
      content.value = cell.content.value;
      break;
    case 'formula':
      content.source = cell.content.source;
      if (cell.content.arrayExtent !== undefined) {
        content.arrayExtent = { rows: cell.content.arrayExtent.rows, columns: cell.content.arrayExtent.columns };
      }
      break;
    case 'blank':
      break;
  }
  obj.content = content;

  if (cell.style) {
    obj.style = serializeStyle(cell.style);
  }

  if (cell.richText?.length) {
    obj.richText = cell.richText.map(run => ({
      text: run.text,
      ...(run.style ? { style: { ...run.style } } : {}),
    }));
  }

  if (cell.requiresExternalCalculation) {
    obj.requiresExternalCalculation = true;
  }

  if (cell.cache) {
    obj.cache = {
      kind: cell.cache.kind,
      value: cell.cache.value,
    };
  }

  return obj;
}

export const NativePackage = {
  load: loadNativePackage,
  save: saveNativePackage,
};

function readCfvoThreshold(raw: unknown, prop: string): CfvoThreshold {
  const obj = requireObject(raw, prop);
  rejectUnknown(obj, 'type', 'value');
  return {
    type: requireString(requireProperty(obj, 'type'), `${prop}.type`) as CfvoType,
    ...(Object.hasOwn(obj, 'value') ? { value: requireString(obj.value, `${prop}.value`) } : {}),
  };
}

function readConditionalFormats(root: Record<string, unknown>): readonly ConditionalFormatRule[] | undefined {
  if (!Object.hasOwn(root, 'conditionalFormats')) return undefined;
  const val = root.conditionalFormats;
  if (!Array.isArray(val)) {
    throw new PackageException('conditionalFormats must be an array.');
  }
  return val.map(readConditionalFormatRule);
}

function readConditionalFormatRule(raw: unknown): ConditionalFormatRule {
  const obj = requireObject(raw, 'conditionalFormat');
  const id = requireGuid(requireProperty(obj, 'id'), 'id');
  const priority = requireInt(requireProperty(obj, 'priority'), 'priority');
  const stopIfTrue = Object.hasOwn(obj, 'stopIfTrue') ? requireBool(obj.stopIfTrue, 'stopIfTrue') : undefined;
  const appliesToRaw = requireProperty(obj, 'appliesTo');
  if (!Array.isArray(appliesToRaw)) {
    throw new PackageException('conditionalFormat.appliesTo must be an array.');
  }
  const appliesTo = appliesToRaw.map((item, idx) => readPivotExtent(item, `appliesTo[${idx}]`));
  const kind = requireString(requireProperty(obj, 'kind'), 'kind');

  const base = {
    id,
    priority,
    ...(stopIfTrue !== undefined ? { stopIfTrue } : {}),
    appliesTo,
  };

  switch (kind) {
    case 'cellIs': {
      rejectUnknown(obj, 'id', 'priority', 'stopIfTrue', 'appliesTo', 'kind', 'operator', 'formula1', 'formula2', 'dxf');
      return {
        ...base,
        kind: 'cellIs',
        operator: requireString(requireProperty(obj, 'operator'), 'operator') as CellIsOperator,
        formula1: requireString(requireProperty(obj, 'formula1'), 'formula1'),
        ...(Object.hasOwn(obj, 'formula2') ? { formula2: requireString(obj.formula2, 'formula2') } : {}),
        dxf: readStyle(requireObject(requireProperty(obj, 'dxf'), 'dxf'), true) ?? {},
      };
    }
    case 'text': {
      rejectUnknown(obj, 'id', 'priority', 'stopIfTrue', 'appliesTo', 'kind', 'operator', 'text', 'dxf');
      return {
        ...base,
        kind: 'text',
        operator: requireString(requireProperty(obj, 'operator'), 'operator') as TextRuleOperator,
        ...(Object.hasOwn(obj, 'text') ? { text: requireString(obj.text, 'text') } : {}),
        dxf: readStyle(requireObject(requireProperty(obj, 'dxf'), 'dxf'), true) ?? {},
      };
    }
    case 'dateOccurring': {
      rejectUnknown(obj, 'id', 'priority', 'stopIfTrue', 'appliesTo', 'kind', 'timePeriod', 'dxf');
      return {
        ...base,
        kind: 'dateOccurring',
        timePeriod: requireString(requireProperty(obj, 'timePeriod'), 'timePeriod') as DateTimePeriod,
        dxf: readStyle(requireObject(requireProperty(obj, 'dxf'), 'dxf'), true) ?? {},
      };
    }
    case 'duplicateUnique': {
      rejectUnknown(obj, 'id', 'priority', 'stopIfTrue', 'appliesTo', 'kind', 'mode', 'dxf');
      const mode = requireString(requireProperty(obj, 'mode'), 'mode');
      if (mode !== 'duplicate' && mode !== 'unique') {
        throw new PackageException(`Invalid duplicateUnique mode '${mode}'.`);
      }
      return {
        ...base,
        kind: 'duplicateUnique',
        mode,
        dxf: readStyle(requireObject(requireProperty(obj, 'dxf'), 'dxf'), true) ?? {},
      };
    }
    case 'topBottom': {
      rejectUnknown(obj, 'id', 'priority', 'stopIfTrue', 'appliesTo', 'kind', 'rank', 'bottom', 'percent', 'dxf');
      return {
        ...base,
        kind: 'topBottom',
        rank: requireInt(requireProperty(obj, 'rank'), 'rank'),
        bottom: requireBool(requireProperty(obj, 'bottom'), 'bottom'),
        percent: requireBool(requireProperty(obj, 'percent'), 'percent'),
        dxf: readStyle(requireObject(requireProperty(obj, 'dxf'), 'dxf'), true) ?? {},
      };
    }
    case 'aboveAverage': {
      rejectUnknown(obj, 'id', 'priority', 'stopIfTrue', 'appliesTo', 'kind', 'above', 'equalAverage', 'stdDev', 'dxf');
      return {
        ...base,
        kind: 'aboveAverage',
        above: requireBool(requireProperty(obj, 'above'), 'above'),
        ...(Object.hasOwn(obj, 'equalAverage') ? { equalAverage: requireBool(obj.equalAverage, 'equalAverage') } : {}),
        ...(Object.hasOwn(obj, 'stdDev') ? { stdDev: requireInt(obj.stdDev, 'stdDev') } : {}),
        dxf: readStyle(requireObject(requireProperty(obj, 'dxf'), 'dxf'), true) ?? {},
      };
    }
    case 'formula': {
      rejectUnknown(obj, 'id', 'priority', 'stopIfTrue', 'appliesTo', 'kind', 'formula', 'dxf');
      return {
        ...base,
        kind: 'formula',
        formula: requireString(requireProperty(obj, 'formula'), 'formula'),
        dxf: readStyle(requireObject(requireProperty(obj, 'dxf'), 'dxf'), true) ?? {},
      };
    }
    case 'colorScale': {
      rejectUnknown(obj, 'id', 'priority', 'stopIfTrue', 'appliesTo', 'kind', 'stops');
      const stopsRaw = requireProperty(obj, 'stops');
      if (!Array.isArray(stopsRaw) || (stopsRaw.length !== 2 && stopsRaw.length !== 3)) {
        throw new PackageException('colorScale.stops must have 2 or 3 entries.');
      }
      const stops = stopsRaw.map((item, idx) => {
        const sObj = requireObject(item, `stops[${idx}]`);
        rejectUnknown(sObj, 'type', 'value', 'color');
        return {
          type: requireString(requireProperty(sObj, 'type'), `stops[${idx}].type`) as CfvoType,
          ...(Object.hasOwn(sObj, 'value') ? { value: requireString(sObj.value, `stops[${idx}].value`) } : {}),
          color: requireString(requireProperty(sObj, 'color'), `stops[${idx}].color`).toUpperCase(),
        };
      });
      return {
        ...base,
        kind: 'colorScale',
        stops: stops as unknown as readonly [ColorScaleStop, ColorScaleStop] | readonly [ColorScaleStop, ColorScaleStop, ColorScaleStop],
      };
    }
    case 'dataBar': {
      rejectUnknown(
        obj, 'id', 'priority', 'stopIfTrue', 'appliesTo', 'kind',
        'min', 'max', 'color', 'fillType', 'borderColor', 'negativeColor', 'negativeBorderColor',
        'axisPosition', 'axisColor', 'direction', 'showValue',
      );
      return {
        ...base,
        kind: 'dataBar',
        min: readCfvoThreshold(requireProperty(obj, 'min'), 'min'),
        max: readCfvoThreshold(requireProperty(obj, 'max'), 'max'),
        color: requireString(requireProperty(obj, 'color'), 'color').toUpperCase(),
        ...(Object.hasOwn(obj, 'fillType') ? { fillType: requireString(obj.fillType, 'fillType') as DataBarFillType } : {}),
        ...(Object.hasOwn(obj, 'borderColor') ? { borderColor: requireString(obj.borderColor, 'borderColor').toUpperCase() } : {}),
        ...(Object.hasOwn(obj, 'negativeColor') ? { negativeColor: requireString(obj.negativeColor, 'negativeColor').toUpperCase() } : {}),
        ...(Object.hasOwn(obj, 'negativeBorderColor')
          ? { negativeBorderColor: requireString(obj.negativeBorderColor, 'negativeBorderColor').toUpperCase() } : {}),
        ...(Object.hasOwn(obj, 'axisPosition') ? { axisPosition: requireString(obj.axisPosition, 'axisPosition') as DataBarAxisPosition } : {}),
        ...(Object.hasOwn(obj, 'axisColor') ? { axisColor: requireString(obj.axisColor, 'axisColor').toUpperCase() } : {}),
        ...(Object.hasOwn(obj, 'direction') ? { direction: requireString(obj.direction, 'direction') as DataBarDirection } : {}),
        ...(Object.hasOwn(obj, 'showValue') ? { showValue: requireBool(obj.showValue, 'showValue') } : {}),
      };
    }
    case 'iconSet': {
      rejectUnknown(obj, 'id', 'priority', 'stopIfTrue', 'appliesTo', 'kind', 'iconSet', 'thresholds', 'reverse', 'showIconOnly');
      const threshRaw = requireProperty(obj, 'thresholds');
      if (!Array.isArray(threshRaw)) {
        throw new PackageException('iconSet.thresholds must be an array.');
      }
      const thresholds = threshRaw.map((item, idx) => {
        const tObj = requireObject(item, `thresholds[${idx}]`);
        rejectUnknown(tObj, 'type', 'value', 'gte');
        return {
          type: requireString(requireProperty(tObj, 'type'), `thresholds[${idx}].type`) as IconSetThreshold['type'],
          value: requireString(requireProperty(tObj, 'value'), `thresholds[${idx}].value`),
          ...(Object.hasOwn(tObj, 'gte') ? { gte: requireBool(tObj.gte, `thresholds[${idx}].gte`) } : {}),
        };
      });
      return {
        ...base,
        kind: 'iconSet',
        iconSet: requireString(requireProperty(obj, 'iconSet'), 'iconSet') as IconSetName,
        thresholds,
        ...(Object.hasOwn(obj, 'reverse') ? { reverse: requireBool(obj.reverse, 'reverse') } : {}),
        ...(Object.hasOwn(obj, 'showIconOnly') ? { showIconOnly: requireBool(obj.showIconOnly, 'showIconOnly') } : {}),
      };
    }
    default:
      throw new PackageException(`Invalid conditional format kind '${kind}'.`);
  }
}

function serializeConditionalFormatRule(rule: ConditionalFormatRule): Record<string, unknown> {
  const base: Record<string, unknown> = {
    id: rule.id,
    priority: rule.priority,
    ...(rule.stopIfTrue !== undefined ? { stopIfTrue: rule.stopIfTrue } : {}),
    appliesTo: rule.appliesTo.map(area => ({
      row: area.row,
      column: area.column,
      rows: area.rows,
      columns: area.columns,
    })),
    kind: rule.kind,
  };
  switch (rule.kind) {
    case 'cellIs':
      return {
        ...base,
        operator: rule.operator,
        formula1: rule.formula1,
        ...(rule.formula2 !== undefined ? { formula2: rule.formula2 } : {}),
        dxf: serializeStyle(rule.dxf),
      };
    case 'text':
      return {
        ...base,
        operator: rule.operator,
        ...(rule.text !== undefined ? { text: rule.text } : {}),
        dxf: serializeStyle(rule.dxf),
      };
    case 'dateOccurring':
      return { ...base, timePeriod: rule.timePeriod, dxf: serializeStyle(rule.dxf) };
    case 'duplicateUnique':
      return { ...base, mode: rule.mode, dxf: serializeStyle(rule.dxf) };
    case 'topBottom':
      return { ...base, rank: rule.rank, bottom: rule.bottom, percent: rule.percent, dxf: serializeStyle(rule.dxf) };
    case 'aboveAverage':
      return {
        ...base,
        above: rule.above,
        ...(rule.equalAverage !== undefined ? { equalAverage: rule.equalAverage } : {}),
        ...(rule.stdDev !== undefined ? { stdDev: rule.stdDev } : {}),
        dxf: serializeStyle(rule.dxf),
      };
    case 'formula':
      return { ...base, formula: rule.formula, dxf: serializeStyle(rule.dxf) };
    case 'colorScale':
      return {
        ...base,
        stops: rule.stops.map(s => ({
          type: s.type,
          ...(s.value !== undefined ? { value: s.value } : {}),
          color: s.color,
        })),
      };
    case 'dataBar':
      return {
        ...base,
        min: { type: rule.min.type, ...(rule.min.value !== undefined ? { value: rule.min.value } : {}) },
        max: { type: rule.max.type, ...(rule.max.value !== undefined ? { value: rule.max.value } : {}) },
        color: rule.color,
        ...(rule.fillType !== undefined ? { fillType: rule.fillType } : {}),
        ...(rule.borderColor !== undefined ? { borderColor: rule.borderColor } : {}),
        ...(rule.negativeColor !== undefined ? { negativeColor: rule.negativeColor } : {}),
        ...(rule.negativeBorderColor !== undefined ? { negativeBorderColor: rule.negativeBorderColor } : {}),
        ...(rule.axisPosition !== undefined ? { axisPosition: rule.axisPosition } : {}),
        ...(rule.axisColor !== undefined ? { axisColor: rule.axisColor } : {}),
        ...(rule.direction !== undefined ? { direction: rule.direction } : {}),
        ...(rule.showValue !== undefined ? { showValue: rule.showValue } : {}),
      };
    case 'iconSet':
      return {
        ...base,
        iconSet: rule.iconSet,
        thresholds: rule.thresholds.map(t => ({
          type: t.type,
          value: t.value,
          ...(t.gte !== undefined ? { gte: t.gte } : {}),
        })),
        ...(rule.reverse !== undefined ? { reverse: rule.reverse } : {}),
        ...(rule.showIconOnly !== undefined ? { showIconOnly: rule.showIconOnly } : {}),
      };
  }
}

function readSparklineGroups(root: Record<string, unknown>): readonly SparklineGroup[] | undefined {
  if (!Object.hasOwn(root, 'sparklineGroups')) return undefined;
  const val = root.sparklineGroups;
  if (!Array.isArray(val)) {
    throw new PackageException('sparklineGroups must be an array.');
  }
  return val.map(readSparklineGroup);
}

function readSparklineGroup(raw: unknown): SparklineGroup {
  const obj = requireObject(raw, 'sparklineGroup');
  rejectUnknown(
    obj,
    'id', 'type', 'sparklines', 'stylePreset', 'lineWeight',
    'displayEmptyCellsAs', 'displayHidden', 'rightToLeft', 'displayXAxis',
    'markers', 'high', 'low', 'first', 'last', 'negative',
    'dateAxis', 'dateAxisRange', 'minAxisType', 'maxAxisType',
    'manualMin', 'manualMax', 'colors',
  );
  const id = requireGuid(requireProperty(obj, 'id'), 'id');
  const type = requireString(requireProperty(obj, 'type'), 'type') as SparklineType;
  const itemsRaw = requireProperty(obj, 'sparklines');
  if (!Array.isArray(itemsRaw)) {
    throw new PackageException('sparklineGroup.sparklines must be an array.');
  }
  const sparklines: SparklineItem[] = itemsRaw.map((entry, idx) => {
    const itemObj = requireObject(entry, `sparklines[${idx}]`);
    rejectUnknown(itemObj, 'location', 'formula');
    const locObj = requireObject(requireProperty(itemObj, 'location'), `sparklines[${idx}].location`);
    rejectUnknown(locObj, 'row', 'column');
    return {
      location: {
        row: requireInt(requireProperty(locObj, 'row'), `sparklines[${idx}].location.row`),
        column: requireInt(requireProperty(locObj, 'column'), `sparklines[${idx}].location.column`),
      },
      formula: requireString(requireProperty(itemObj, 'formula'), `sparklines[${idx}].formula`),
    };
  });

  let colors: SparklineColors | undefined;
  if (Object.hasOwn(obj, 'colors')) {
    const cObj = requireObject(obj.colors, 'colors');
    rejectUnknown(cObj, ...sparklineColorKeys);
    const parsed: Record<string, string> = {};
    for (const key of sparklineColorKeys) {
      if (Object.hasOwn(cObj, key)) {
        parsed[key] = requireString(cObj[key], `colors.${key}`).toUpperCase();
      }
    }
    colors = parsed as SparklineColors;
  }

  return {
    id,
    type,
    sparklines,
    ...(Object.hasOwn(obj, 'stylePreset') ? { stylePreset: requireString(obj.stylePreset, 'stylePreset') } : {}),
    ...(Object.hasOwn(obj, 'lineWeight') ? { lineWeight: requireFinite(obj.lineWeight, 'lineWeight') } : {}),
    ...(Object.hasOwn(obj, 'displayEmptyCellsAs')
      ? { displayEmptyCellsAs: requireString(obj.displayEmptyCellsAs, 'displayEmptyCellsAs') as SparklineEmptyCellMode } : {}),
    ...(Object.hasOwn(obj, 'displayHidden') ? { displayHidden: requireBool(obj.displayHidden, 'displayHidden') } : {}),
    ...(Object.hasOwn(obj, 'rightToLeft') ? { rightToLeft: requireBool(obj.rightToLeft, 'rightToLeft') } : {}),
    ...(Object.hasOwn(obj, 'displayXAxis') ? { displayXAxis: requireBool(obj.displayXAxis, 'displayXAxis') } : {}),
    ...(Object.hasOwn(obj, 'markers') ? { markers: requireBool(obj.markers, 'markers') } : {}),
    ...(Object.hasOwn(obj, 'high') ? { high: requireBool(obj.high, 'high') } : {}),
    ...(Object.hasOwn(obj, 'low') ? { low: requireBool(obj.low, 'low') } : {}),
    ...(Object.hasOwn(obj, 'first') ? { first: requireBool(obj.first, 'first') } : {}),
    ...(Object.hasOwn(obj, 'last') ? { last: requireBool(obj.last, 'last') } : {}),
    ...(Object.hasOwn(obj, 'negative') ? { negative: requireBool(obj.negative, 'negative') } : {}),
    ...(Object.hasOwn(obj, 'dateAxis') ? { dateAxis: requireBool(obj.dateAxis, 'dateAxis') } : {}),
    ...(Object.hasOwn(obj, 'dateAxisRange') ? { dateAxisRange: requireString(obj.dateAxisRange, 'dateAxisRange') } : {}),
    ...(Object.hasOwn(obj, 'minAxisType')
      ? { minAxisType: requireString(obj.minAxisType, 'minAxisType') as SparklineAxisScaleType } : {}),
    ...(Object.hasOwn(obj, 'maxAxisType')
      ? { maxAxisType: requireString(obj.maxAxisType, 'maxAxisType') as SparklineAxisScaleType } : {}),
    ...(Object.hasOwn(obj, 'manualMin') ? { manualMin: requireFinite(obj.manualMin, 'manualMin') } : {}),
    ...(Object.hasOwn(obj, 'manualMax') ? { manualMax: requireFinite(obj.manualMax, 'manualMax') } : {}),
    ...(colors !== undefined ? { colors } : {}),
  };
}

function serializeSparklineGroup(group: SparklineGroup): Record<string, unknown> {
  return {
    id: group.id,
    type: group.type,
    sparklines: group.sparklines.map(item => ({
      location: { row: item.location.row, column: item.location.column },
      formula: item.formula,
    })),
    ...(group.stylePreset !== undefined ? { stylePreset: group.stylePreset } : {}),
    ...(group.lineWeight !== undefined ? { lineWeight: group.lineWeight } : {}),
    ...(group.displayEmptyCellsAs !== undefined ? { displayEmptyCellsAs: group.displayEmptyCellsAs } : {}),
    ...(group.displayHidden !== undefined ? { displayHidden: group.displayHidden } : {}),
    ...(group.rightToLeft !== undefined ? { rightToLeft: group.rightToLeft } : {}),
    ...(group.displayXAxis !== undefined ? { displayXAxis: group.displayXAxis } : {}),
    ...(group.markers !== undefined ? { markers: group.markers } : {}),
    ...(group.high !== undefined ? { high: group.high } : {}),
    ...(group.low !== undefined ? { low: group.low } : {}),
    ...(group.first !== undefined ? { first: group.first } : {}),
    ...(group.last !== undefined ? { last: group.last } : {}),
    ...(group.negative !== undefined ? { negative: group.negative } : {}),
    ...(group.dateAxis !== undefined ? { dateAxis: group.dateAxis } : {}),
    ...(group.dateAxisRange !== undefined ? { dateAxisRange: group.dateAxisRange } : {}),
    ...(group.minAxisType !== undefined ? { minAxisType: group.minAxisType } : {}),
    ...(group.maxAxisType !== undefined ? { maxAxisType: group.maxAxisType } : {}),
    ...(group.manualMin !== undefined ? { manualMin: group.manualMin } : {}),
    ...(group.manualMax !== undefined ? { manualMax: group.manualMax } : {}),
    ...(group.colors !== undefined ? { colors: { ...group.colors } } : {}),
  };
}

function readDataValidations(root: Record<string, unknown>): readonly DataValidationRule[] | undefined {
  if (!Object.hasOwn(root, 'dataValidations')) return undefined;
  const val = root.dataValidations;
  if (!Array.isArray(val)) {
    throw new PackageException('dataValidations must be an array.');
  }
  return val.map(readDataValidationRule);
}

function readDataValidationRule(raw: unknown): DataValidationRule {
  const obj = requireObject(raw, 'dataValidation');
  rejectUnknown(
    obj,
    'id', 'sqref', 'type', 'operator', 'formula1', 'formula2',
    'allowBlank', 'showDropDown', 'showInputMessage', 'inputTitle', 'inputMessage',
    'showErrorMessage', 'errorStyle', 'errorTitle', 'errorMessage', 'imeMode',
  );
  const id = requireGuid(requireProperty(obj, 'id'), 'id');
  const sqrefRaw = requireProperty(obj, 'sqref');
  if (!Array.isArray(sqrefRaw)) {
    throw new PackageException('dataValidation.sqref must be an array.');
  }
  const sqref = sqrefRaw.map((item, idx) => readPivotExtent(item, `sqref[${idx}]`));
  const type = requireString(requireProperty(obj, 'type'), 'type') as DataValidationType;
  return {
    id,
    sqref,
    type,
    ...(Object.hasOwn(obj, 'operator') ? { operator: requireString(obj.operator, 'operator') as DataValidationOperator } : {}),
    ...(Object.hasOwn(obj, 'formula1') ? { formula1: requireString(obj.formula1, 'formula1') } : {}),
    ...(Object.hasOwn(obj, 'formula2') ? { formula2: requireString(obj.formula2, 'formula2') } : {}),
    ...(Object.hasOwn(obj, 'allowBlank') ? { allowBlank: requireBool(obj.allowBlank, 'allowBlank') } : {}),
    ...(Object.hasOwn(obj, 'showDropDown') ? { showDropDown: requireBool(obj.showDropDown, 'showDropDown') } : {}),
    ...(Object.hasOwn(obj, 'showInputMessage') ? { showInputMessage: requireBool(obj.showInputMessage, 'showInputMessage') } : {}),
    ...(Object.hasOwn(obj, 'inputTitle') ? { inputTitle: requireString(obj.inputTitle, 'inputTitle') } : {}),
    ...(Object.hasOwn(obj, 'inputMessage') ? { inputMessage: requireString(obj.inputMessage, 'inputMessage') } : {}),
    ...(Object.hasOwn(obj, 'showErrorMessage') ? { showErrorMessage: requireBool(obj.showErrorMessage, 'showErrorMessage') } : {}),
    ...(Object.hasOwn(obj, 'errorStyle') ? { errorStyle: requireString(obj.errorStyle, 'errorStyle') as DataValidationErrorStyle } : {}),
    ...(Object.hasOwn(obj, 'errorTitle') ? { errorTitle: requireString(obj.errorTitle, 'errorTitle') } : {}),
    ...(Object.hasOwn(obj, 'errorMessage') ? { errorMessage: requireString(obj.errorMessage, 'errorMessage') } : {}),
    ...(Object.hasOwn(obj, 'imeMode') ? { imeMode: requireString(obj.imeMode, 'imeMode') as DataValidationImeMode } : {}),
  };
}

function serializeDataValidationRule(rule: DataValidationRule): Record<string, unknown> {
  return {
    id: rule.id,
    sqref: rule.sqref.map(area => ({
      row: area.row,
      column: area.column,
      rows: area.rows,
      columns: area.columns,
    })),
    type: rule.type,
    ...(rule.operator !== undefined ? { operator: rule.operator } : {}),
    ...(rule.formula1 !== undefined ? { formula1: rule.formula1 } : {}),
    ...(rule.formula2 !== undefined ? { formula2: rule.formula2 } : {}),
    ...(rule.allowBlank !== undefined ? { allowBlank: rule.allowBlank } : {}),
    ...(rule.showDropDown !== undefined ? { showDropDown: rule.showDropDown } : {}),
    ...(rule.showInputMessage !== undefined ? { showInputMessage: rule.showInputMessage } : {}),
    ...(rule.inputTitle !== undefined ? { inputTitle: rule.inputTitle } : {}),
    ...(rule.inputMessage !== undefined ? { inputMessage: rule.inputMessage } : {}),
    ...(rule.showErrorMessage !== undefined ? { showErrorMessage: rule.showErrorMessage } : {}),
    ...(rule.errorStyle !== undefined ? { errorStyle: rule.errorStyle } : {}),
    ...(rule.errorTitle !== undefined ? { errorTitle: rule.errorTitle } : {}),
    ...(rule.errorMessage !== undefined ? { errorMessage: rule.errorMessage } : {}),
    ...(rule.imeMode !== undefined ? { imeMode: rule.imeMode } : {}),
  };
}

function readComments(root: Record<string, unknown>): readonly CellComment[] | undefined {
  if (!Object.hasOwn(root, 'comments')) return undefined;
  const val = root.comments;
  if (!Array.isArray(val)) {
    throw new PackageException('comments must be an array.');
  }
  return val.map(readComment);
}

function readComment(raw: unknown): CellComment {
  const obj = requireObject(raw, 'comment');
  rejectUnknown(obj, 'row', 'column', 'author', 'text', 'visible', 'offsetX', 'offsetY', 'width', 'height');
  const row = requireInt(requireProperty(obj, 'row'), 'comment.row');
  const column = requireInt(requireProperty(obj, 'column'), 'comment.column');
  const author = requireString(requireProperty(obj, 'author'), 'comment.author');
  const text = requireString(requireProperty(obj, 'text'), 'comment.text');
  return {
    row,
    column,
    author,
    text,
    ...(Object.hasOwn(obj, 'visible') ? { visible: requireBool(obj.visible, 'comment.visible') } : {}),
    ...(Object.hasOwn(obj, 'offsetX') ? { offsetX: requireFinite(obj.offsetX, 'comment.offsetX') } : {}),
    ...(Object.hasOwn(obj, 'offsetY') ? { offsetY: requireFinite(obj.offsetY, 'comment.offsetY') } : {}),
    ...(Object.hasOwn(obj, 'width') ? { width: requireFinite(obj.width, 'comment.width') } : {}),
    ...(Object.hasOwn(obj, 'height') ? { height: requireFinite(obj.height, 'comment.height') } : {}),
  };
}

function serializeComment(comment: CellComment): Record<string, unknown> {
  return {
    row: comment.row,
    column: comment.column,
    author: comment.author,
    text: comment.text,
    ...(comment.visible !== undefined ? { visible: comment.visible } : {}),
    ...(comment.offsetX !== undefined ? { offsetX: comment.offsetX } : {}),
    ...(comment.offsetY !== undefined ? { offsetY: comment.offsetY } : {}),
    ...(comment.width !== undefined ? { width: comment.width } : {}),
    ...(comment.height !== undefined ? { height: comment.height } : {}),
  };
}

function readHyperlinks(root: Record<string, unknown>): readonly CellHyperlink[] | undefined {
  if (!Object.hasOwn(root, 'hyperlinks')) return undefined;
  const val = root.hyperlinks;
  if (!Array.isArray(val)) {
    throw new PackageException('hyperlinks must be an array.');
  }
  return val.map(readHyperlink);
}

function readHyperlink(raw: unknown): CellHyperlink {
  const obj = requireObject(raw, 'hyperlink');
  rejectUnknown(obj, 'row', 'column', 'target', 'location', 'tooltip');
  const row = requireInt(requireProperty(obj, 'row'), 'hyperlink.row');
  const column = requireInt(requireProperty(obj, 'column'), 'hyperlink.column');
  const target = Object.hasOwn(obj, 'target') ? requireString(obj.target, 'hyperlink.target') : undefined;
  const location = Object.hasOwn(obj, 'location') ? requireString(obj.location, 'hyperlink.location') : undefined;
  const tooltip = Object.hasOwn(obj, 'tooltip') ? requireString(obj.tooltip, 'hyperlink.tooltip') : undefined;
  if (target !== undefined && !isValidHyperlinkTarget(target)) {
    throw new PackageException('hyperlink.target has an invalid or unsupported URI scheme.');
  }
  return {
    row,
    column,
    ...(target !== undefined ? { target } : {}),
    ...(location !== undefined ? { location } : {}),
    ...(tooltip !== undefined ? { tooltip } : {}),
  };
}

function serializeHyperlink(link: CellHyperlink): Record<string, unknown> {
  return {
    row: link.row,
    column: link.column,
    ...(link.target !== undefined ? { target: link.target } : {}),
    ...(link.location !== undefined ? { location: link.location } : {}),
    ...(link.tooltip !== undefined ? { tooltip: link.tooltip } : {}),
  };
}

function readInkStrokes(root: Record<string, unknown>): readonly InkStroke[] | undefined {
  if (!Object.hasOwn(root, 'inkStrokes')) return undefined;
  const val = root.inkStrokes;
  if (!Array.isArray(val)) {
    throw new PackageException('inkStrokes must be an array.');
  }
  return val.map(readInkStroke);
}

function readInkStroke(raw: unknown): InkStroke {
  const obj = requireObject(raw, 'inkStroke');
  rejectUnknown(
    obj,
    'id', 'name', 'tool', 'colorRgb', 'effect', 'width', 'opacity', 'dash',
    'points', 'zIndex', 'rotation', 'groupId', 'hidden', 'lockAspectRatio', 'altText', 'decorative',
  );
  const id = requireGuid(requireProperty(obj, 'id'), 'inkStroke.id');
  const name = Object.hasOwn(obj, 'name') ? requireString(obj.name, 'inkStroke.name') : undefined;
  const tool = requireString(requireProperty(obj, 'tool'), 'inkStroke.tool');
  if (!isValidInkTool(tool)) {
    throw new PackageException('inkStroke.tool is invalid.');
  }
  const colorRgb = requireString(requireProperty(obj, 'colorRgb'), 'inkStroke.colorRgb');
  const effect = Object.hasOwn(obj, 'effect') ? requireString(obj.effect, 'inkStroke.effect') : undefined;
  if (effect !== undefined && !isValidInkEffect(effect)) {
    throw new PackageException('inkStroke.effect is invalid.');
  }
  const width = requireFinite(requireProperty(obj, 'width'), 'inkStroke.width');
  const opacity = requireFinite(requireProperty(obj, 'opacity'), 'inkStroke.opacity');
  const dash = Object.hasOwn(obj, 'dash') ? requireString(obj.dash, 'inkStroke.dash') : undefined;
  if (dash !== undefined && !isValidDrawingLineDash(dash)) {
    throw new PackageException('inkStroke.dash is invalid.');
  }
  const pointsRaw = requireProperty(obj, 'points');
  if (!Array.isArray(pointsRaw)) {
    throw new PackageException('inkStroke.points must be an array.');
  }
  const points: InkPoint[] = pointsRaw.map(ptRaw => {
    const ptObj = requireObject(ptRaw, 'inkStroke.point');
    rejectUnknown(ptObj, 'x', 'y', 'pressure');
    const x = requireFinite(requireProperty(ptObj, 'x'), 'inkStroke.point.x');
    const y = requireFinite(requireProperty(ptObj, 'y'), 'inkStroke.point.y');
    const pressure = Object.hasOwn(ptObj, 'pressure')
      ? requireFinite(ptObj.pressure, 'inkStroke.point.pressure')
      : undefined;
    return { x, y, ...(pressure !== undefined ? { pressure } : {}) };
  });
  const zIndex = Object.hasOwn(obj, 'zIndex') ? requireFinite(obj.zIndex, 'inkStroke.zIndex') : undefined;
  const rotation = Object.hasOwn(obj, 'rotation') ? requireFinite(obj.rotation, 'inkStroke.rotation') : undefined;
  const groupId = Object.hasOwn(obj, 'groupId') ? requireGuid(obj.groupId, 'inkStroke.groupId') : undefined;
  const hidden = Object.hasOwn(obj, 'hidden') ? requireBool(obj.hidden, 'inkStroke.hidden') : undefined;
  const lockAspectRatio = Object.hasOwn(obj, 'lockAspectRatio')
    ? requireBool(obj.lockAspectRatio, 'inkStroke.lockAspectRatio')
    : undefined;
  const altText = Object.hasOwn(obj, 'altText') ? requireString(obj.altText, 'inkStroke.altText') : undefined;
  const decorative = Object.hasOwn(obj, 'decorative') ? requireBool(obj.decorative, 'inkStroke.decorative') : undefined;

  return {
    id,
    ...(name !== undefined ? { name } : {}),
    tool,
    colorRgb,
    ...(effect !== undefined ? { effect } : {}),
    width,
    opacity,
    ...(dash !== undefined ? { dash } : {}),
    points,
    ...(zIndex !== undefined ? { zIndex } : {}),
    ...(rotation !== undefined ? { rotation } : {}),
    ...(groupId !== undefined ? { groupId } : {}),
    ...(hidden !== undefined ? { hidden } : {}),
    ...(lockAspectRatio !== undefined ? { lockAspectRatio } : {}),
    ...(altText !== undefined ? { altText } : {}),
    ...(decorative !== undefined ? { decorative } : {}),
  };
}

function serializeInkStroke(stroke: InkStroke): Record<string, unknown> {
  return {
    id: stroke.id,
    ...(stroke.name !== undefined ? { name: stroke.name } : {}),
    tool: stroke.tool,
    colorRgb: stroke.colorRgb,
    ...(stroke.effect !== undefined ? { effect: stroke.effect } : {}),
    width: stroke.width,
    opacity: stroke.opacity,
    ...(stroke.dash !== undefined ? { dash: stroke.dash } : {}),
    points: stroke.points.map(pt => ({
      x: pt.x,
      y: pt.y,
      ...(pt.pressure !== undefined ? { pressure: pt.pressure } : {}),
    })),
    ...(stroke.zIndex !== undefined ? { zIndex: stroke.zIndex } : {}),
    ...(stroke.rotation !== undefined ? { rotation: stroke.rotation } : {}),
    ...(stroke.groupId !== undefined ? { groupId: stroke.groupId } : {}),
    ...(stroke.hidden !== undefined ? { hidden: stroke.hidden } : {}),
    ...(stroke.lockAspectRatio !== undefined ? { lockAspectRatio: stroke.lockAspectRatio } : {}),
    ...(stroke.altText !== undefined ? { altText: stroke.altText } : {}),
    ...(stroke.decorative !== undefined ? { decorative: stroke.decorative } : {}),
  };
}
