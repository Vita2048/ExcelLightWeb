import type { Element } from '@xmldom/xmldom';
import { extractTimelineDateBounds } from '../../calculation/pivot-engine';
import {
  addDaysToIsoDate,
  isValidTimelineStyle,
  nextTimelineName,
  timelineLevels,
  type TimelineDocument,
  type TimelineLevel,
  type TimelineStyleId,
} from '../../core/timeline';
import type { DocumentId, IdFactory, SheetDocument, WorkbookDocument } from '../../core/workbook';
import type { PivotTableDocument } from '../../core/pivot';

export const timelineContentType = 'application/vnd.ms-excel.timeline+xml';
export const timelineCacheContentType = 'application/vnd.ms-excel.timelineCache+xml';
export const timelineRelType = 'http://schemas.microsoft.com/office/2011/relationships/timeline';
export const timelineCacheRelType = 'http://schemas.microsoft.com/office/2011/relationships/timelineCache';

export const timelineDrawingExtUri = '{7E03D99C-DC04-49d9-9315-930204A7B6E9}';
export const timelineSheetExtUri = '{7E03D99C-DC04-49d9-9315-930204A7B6E9}';
export const timelineWorkbookExtUri = '{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}';

function escapeXml(value: string): string {
  return value
    .replace(/&/gu, '&amp;')
    .replace(/</gu, '&lt;')
    .replace(/>/gu, '&gt;')
    .replace(/"/gu, '&quot;');
}

export function levelToOoxml(level: TimelineLevel): number {
  if (level === 'years') return 0;
  if (level === 'quarters') return 1;
  if (level === 'months') return 2;
  return 3;
}

export function ooxmlToLevel(raw: string | null | undefined): TimelineLevel {
  const n = Number(raw);
  if (n === 0) return 'years';
  if (n === 1) return 'quarters';
  if (n === 3) return 'days';
  if (raw && timelineLevels.includes(raw as TimelineLevel)) return raw as TimelineLevel;
  return 'months';
}

export interface ExportedTimelinePart {
  readonly timelineNumber: number;
  readonly timeline: TimelineDocument;
  readonly timelinePath: string;
  readonly cachePath: string;
  readonly cacheName: string;
  readonly xml: string;
  readonly cacheXml: string;
}

export interface WorkbookTimelinesExport {
  readonly allTimelines: readonly ExportedTimelinePart[];
  readonly bySheetId: ReadonlyMap<DocumentId, readonly ExportedTimelinePart[]>;
}

/**
 * Builds OOXML timeline & timelineCache parts for all timelines in the workbook.
 * Exclusive OOXML endDate is encoded as `endDate + 1 day` at `T00:00:00` matching Excel.
 */
export function buildWorkbookTimelinesExport(
  document: WorkbookDocument,
  pivotCacheIdByPivotId?: ReadonlyMap<DocumentId, number>,
  nameOverrides?: ReadonlyMap<DocumentId, string>,
): WorkbookTimelinesExport {
  const allTimelines: ExportedTimelinePart[] = [];
  const bySheetId = new Map<DocumentId, ExportedTimelinePart[]>();
  const pivotsById = new Map<DocumentId, PivotTableDocument>((document.pivots ?? []).map(p => [p.id, p]));
  const usedNames = new Set<string>();

  const list = document.timelines ?? [];
  for (let i = 0; i < list.length; i++) {
    const timeline = list[i]!;
    const timelineNumber = i + 1;
    const rawCacheName = `NativeTimeline_${timeline.name.replace(/[^A-Za-z0-9_]/gu, '_')}`;
    let cacheName = rawCacheName;
    let suffix = 1;
    while (usedNames.has(cacheName.toLowerCase())) {
      cacheName = `${rawCacheName}_${suffix++}`;
    }
    usedNames.add(cacheName.toLowerCase());

    const pivotRefs = timeline.pivotIds
      .map(id => pivotsById.get(id))
      .filter((p): p is PivotTableDocument => p !== undefined)
      .map(p => `<pivotTable tabId="${document.sheets.findIndex(s => s.id === p.target.sheetId) + 1}" name="${escapeXml(p.name)}"/>`)
      .join('');

    const styleAttr = timeline.style.startsWith('CustomTimelineStyle')
      ? 'TimeSlicerStyleLight1'
      : timeline.style;

    const dataBounds = extractTimelineDateBounds(document, timeline.pivotIds, timeline.fieldName);
    const minDate = dataBounds?.minDate ?? timeline.startDate;
    const maxDate = dataBounds?.maxDate ?? timeline.endDate;
    const scrollPosDate = timeline.startDate ?? minDate;

    const exportName = nameOverrides?.get(timeline.id) ?? timeline.name;
    const timelineAttrs: string[] = [
      `name="${escapeXml(exportName)}"`,
      `cache="${escapeXml(cacheName)}"`,
      `caption="${escapeXml(timeline.caption)}"`,
    ];
    if (timeline.showHeader === false) timelineAttrs.push('showHeader="0"');
    if (timeline.showSelectionLabel === false) timelineAttrs.push('showSelectionLabel="0"');
    if (timeline.showTimeLevel === false) timelineAttrs.push('showTimeLevel="0"');
    if (timeline.showScrollbar === false) timelineAttrs.push('showHorizontalScrollbar="0"');
    timelineAttrs.push(`level="${levelToOoxml(timeline.level)}"`);
    timelineAttrs.push(`selectionLevel="${levelToOoxml(timeline.level)}"`);
    if (scrollPosDate) timelineAttrs.push(`scrollPosition="${escapeXml(scrollPosDate)}T00:00:00"`);
    if (styleAttr && styleAttr !== 'TimeSlicerStyleLight1') timelineAttrs.push(`style="${escapeXml(styleAttr)}"`);

    const xml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<timelines xmlns="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">` +
      `<timeline ${timelineAttrs.join(' ')}/>` +
      `</timelines>`;

    const firstPivotId = timeline.pivotIds.find(id => pivotCacheIdByPivotId?.has(id));
    const pivotCacheId = (firstPivotId ? pivotCacheIdByPivotId?.get(firstPivotId) : undefined) ?? 1;
    const hasFilter = Boolean(timeline.startDate && timeline.endDate);
    const filterTypeAttr = hasFilter ? ' filterType="dateBetween"' : '';
    const selectionFilterXml = hasFilter
      ? `<selection startDate="${escapeXml(timeline.startDate!)}T00:00:00" endDate="${escapeXml(timeline.endDate!)}T00:00:00"/>`
      : '';
    const boundsXml = minDate && maxDate
      ? `<bounds startDate="${escapeXml(minDate.slice(0, 4))}-01-01T00:00:00" endDate="${Number(maxDate.slice(0, 4)) + 1}-01-01T00:00:00"/>`
      : '';

    const cacheXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<timelineCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" ` +
      `name="${escapeXml(cacheName)}" sourceName="${escapeXml(timeline.fieldName)}">` +
      `<pivotTables>${pivotRefs}</pivotTables>` +
      `<state minimalRefreshVersion="6" lastRefreshVersion="6" pivotCacheId="${pivotCacheId}"${filterTypeAttr}>${selectionFilterXml}${boundsXml}</state>` +
      `</timelineCacheDefinition>`;

    const part: ExportedTimelinePart = {
      timelineNumber,
      timeline,
      timelinePath: `xl/timelines/timeline${timelineNumber}.xml`,
      cachePath: `xl/timelineCaches/timelineCacheDefinition${timelineNumber}.xml`,
      cacheName,
      xml,
      cacheXml,
    };
    allTimelines.push(part);
    const sheetList = bySheetId.get(timeline.sheetId) ?? [];
    sheetList.push(part);
    bySheetId.set(timeline.sheetId, sheetList);
  }

  return { allTimelines, bySheetId };
}

export function buildTimelineGraphicFrameInnerXml(
  timeline: TimelineDocument,
  frameId: number,
  boundsEmu?: { readonly x: number; readonly y: number; readonly cx: number; readonly cy: number },
  exportName?: string,
): string {
  const name = exportName ?? timeline.name;
  const emuPerPx = 9525;
  const cx = boundsEmu?.cx ?? Math.max(emuPerPx, Math.round(timeline.anchor.width * emuPerPx));
  const cy = boundsEmu?.cy ?? Math.max(emuPerPx, Math.round(timeline.anchor.height * emuPerPx));
  const xfrmXml = boundsEmu
    ? `<xdr:xfrm><a:off x="${boundsEmu.x}" y="${boundsEmu.y}"/><a:ext cx="${boundsEmu.cx}" cy="${boundsEmu.cy}"/></xdr:xfrm>`
    : `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>`;
  const fallbackOff = boundsEmu ? `<a:off x="${boundsEmu.x}" y="${boundsEmu.y}"/>` : `<a:off x="0" y="0"/>`;
  const frameXml =
    `<xdr:graphicFrame macro="">` +
    `<xdr:nvGraphicFramePr><xdr:cNvPr id="${frameId}" name="${escapeXml(name)}"/>` +
    `<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
    xfrmXml +
    `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2012/timeslicer">` +
    `<tsle:timeslicer xmlns:tsle="http://schemas.microsoft.com/office/drawing/2012/timeslicer" name="${escapeXml(name)}"/>` +
    `</a:graphicData></a:graphic>` +
    `</xdr:graphicFrame>`;
  if (boundsEmu) return frameXml;

  return (
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">` +
    `<mc:Choice xmlns:tsle="http://schemas.microsoft.com/office/drawing/2012/timeslicer" Requires="tsle">` +
    frameXml +
    `</mc:Choice>` +
    `<mc:Fallback>` +
    `<xdr:sp macro="" textlink="">` +
    `<xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr>` +
    `<xdr:spPr><a:xfrm>${fallbackOff}<a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
    `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/>` +
    `<a:p><a:r><a:rPr sz="1100"/><a:t>Timeline: Works in Excel 2013 or higher. Do not move or resize.</a:t></a:r></a:p>` +
    `</xdr:txBody></xdr:sp>` +
    `</mc:Fallback>` +
    `</mc:AlternateContent>`
  );
}

export function buildTimelineGraphicFrameXml(
  timeline: TimelineDocument,
  frameId: number,
  _sheet: SheetDocument | undefined,
): string {
  const emuPerPx = 9525;
  const row0 = Math.max(0, timeline.anchor.row - 1);
  const col0 = Math.max(0, timeline.anchor.column - 1);
  const colOff = Math.round((timeline.anchor.offsetX ?? 0) * emuPerPx);
  const rowOff = Math.round((timeline.anchor.offsetY ?? 0) * emuPerPx);
  const cx = Math.max(emuPerPx, Math.round(timeline.anchor.width * emuPerPx));
  const cy = Math.max(emuPerPx, Math.round(timeline.anchor.height * emuPerPx));

  return (
    `<xdr:oneCellAnchor>` +
    `<xdr:from><xdr:col>${col0}</xdr:col><xdr:colOff>${colOff}</xdr:colOff>` +
    `<xdr:row>${row0}</xdr:row><xdr:rowOff>${rowOff}</xdr:rowOff></xdr:from>` +
    `<xdr:ext cx="${cx}" cy="${cy}"/>` +
    buildTimelineGraphicFrameInnerXml(timeline, frameId) +
    `<xdr:clientData/>` +
    `</xdr:oneCellAnchor>`
  );
}

export interface ParsedTimelineCacheInfo {
  readonly sourceName: string;
  readonly pivotNames: readonly string[];
  readonly startDate?: string;
  readonly endDate?: string;
}

export function parseTimelineFromElements(
  timelineEl: Element,
  cache: ParsedTimelineCacheInfo,
  sheetId: DocumentId,
  pivotByName: ReadonlyMap<string, DocumentId>,
  existingTimelines: readonly TimelineDocument[],
  makeId: IdFactory,
  anchor?: { row: number; column: number; offsetX?: number; offsetY?: number; width: number; height: number },
  zIndex?: number,
  groupId?: DocumentId,
): TimelineDocument {
  const rawName = timelineEl.getAttribute('name') ?? cache.sourceName;
  const caption = timelineEl.getAttribute('caption') ?? cache.sourceName;
  const styleRaw = timelineEl.getAttribute('style') ?? 'TimeSlicerStyleLight1';
  const style: TimelineStyleId = isValidTimelineStyle(styleRaw) ? styleRaw : 'TimeSlicerStyleLight1';
  const level = ooxmlToLevel(timelineEl.getAttribute('level'));
  const showHeader = timelineEl.getAttribute('showHeader') !== '0';
  const showSelectionLabel = timelineEl.getAttribute('showSelectionLabel') !== '0';
  const showTimeLevel = timelineEl.getAttribute('showTimeLevel') !== '0';
  const showScrollbar = timelineEl.getAttribute('showHorizontalScrollbar') !== '0';

  const pivotIds = cache.pivotNames
    .map(n => pivotByName.get(n.toLowerCase()))
    .filter((id): id is DocumentId => id !== undefined);

  const dummyDoc: WorkbookDocument = {
    id: 'tmp',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [],
    names: [],
    timelines: existingTimelines,
  };

  return {
    id: makeId(),
    name: nextTimelineName(dummyDoc, rawName),
    caption,
    sheetId,
    fieldName: cache.sourceName,
    pivotIds,
    anchor: anchor ?? { row: 2, column: 6, offsetX: 0, offsetY: 0, width: 356, height: 144 },
    level,
    ...(cache.startDate && cache.endDate ? { startDate: cache.startDate, endDate: cache.endDate } : {}),
    style,
    showHeader,
    showSelectionLabel,
    showTimeLevel,
    showScrollbar,
    ...(zIndex !== undefined ? { zIndex } : {}),
    ...(groupId !== undefined ? { groupId } : {}),
  };
}

/**
 * Normalizes an OOXML ISO datetime string (`YYYY-MM-DDTHH:mm:ss`) to an inclusive ISO date.
 * If `isExclusiveEnd` is true, subtracts 1 day from the midnight timestamp.
 */
export function normalizeOoxmlTimelineDate(raw: string | null | undefined, isExclusiveEnd: boolean): string | undefined {
  if (!raw) return undefined;
  const m = /^(\d{4}-\d{2}-\d{2})/u.exec(raw.trim());
  if (!m) return undefined;
  const datePart = m[1]!;
  return isExclusiveEnd ? addDaysToIsoDate(datePart, -1) : datePart;
}
