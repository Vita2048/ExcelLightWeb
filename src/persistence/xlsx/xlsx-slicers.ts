import type { SlicerDocument } from '../../core/slicer';
import type { PivotTableDocument } from '../../core/pivot';
import type { DocumentId, WorkbookDocument } from '../../core/workbook';
import { escapeAttribute } from './xlsx-xml';

export const slicerContentType = 'application/vnd.ms-excel.slicer+xml';
export const slicerCacheContentType = 'application/vnd.ms-excel.slicerCache+xml';
export const slicerRelType = 'http://schemas.microsoft.com/office/2007/relationships/slicer';
export const slicerCacheRelType = 'http://schemas.microsoft.com/office/2007/relationships/slicerCache';
export const slicerWorkbookExtUri = '{BBE1A952-AA13-448e-AADC-164F8A28A991}';
export const slicerSheetExtUri = '{A8765BA9-456A-4dab-B4F3-ACF838C121DE}';

export interface PivotExportSlicerInfo {
  readonly cacheId: number;
  readonly sharedItemsByField: ReadonlyMap<string, readonly string[]>;
}

export interface ExportedSlicerCachePart {
  readonly cacheNumber: number;
  readonly cacheName: string;
  readonly cachePath: string;
  readonly cacheXml: string;
}

export interface ExportedSlicerSheetPart {
  readonly sheetId: DocumentId;
  readonly partNumber: number;
  readonly slicerPath: string;
  readonly slicerXml: string;
  readonly slicers: readonly SlicerDocument[];
}

export interface WorkbookSlicersExport {
  readonly caches: readonly ExportedSlicerCachePart[];
  readonly sheetParts: readonly ExportedSlicerSheetPart[];
  readonly bySheetId: ReadonlyMap<DocumentId, ExportedSlicerSheetPart>;
}

/**
 * Builds OOXML slicer & slicerCache parts matching Excel's structure.
 * Slicers sharing the same source field and connected pivot set share a slicerCache
 * so Excel keeps them linked cleanly (just like Date 1 / Date 2 in SalesDashboard.xlsx).
 */
export function buildWorkbookSlicersExport(
  document: WorkbookDocument,
  pivotInfoByPivotId: ReadonlyMap<DocumentId, PivotExportSlicerInfo>,
  nameOverrides?: ReadonlyMap<DocumentId, string>,
): WorkbookSlicersExport {
  const list = document.slicers ?? [];
  if (list.length === 0) {
    return { caches: [], sheetParts: [], bySheetId: new Map() };
  }

  const pivotsById = new Map<DocumentId, PivotTableDocument>((document.pivots ?? []).map(p => [p.id, p]));
  const caches: ExportedSlicerCachePart[] = [];
  const cacheNameByKey = new Map<string, string>();
  const usedCacheNames = new Set<string>();
  const cacheNameBySlicerId = new Map<DocumentId, string>();

  for (const slicer of list) {
    const pivotKey = [...slicer.pivotIds].sort().join(',');
    const selKey = slicer.selectedItems === undefined ? '*' : [...slicer.selectedItems].sort().join('\u0000');
    const customListKey = slicer.useCustomLists !== false ? '1' : '0';
    const dedupKey = `${slicer.fieldName.toLowerCase()}\u0001${pivotKey}\u0001${selKey}\u0001${customListKey}`;
    const existing = cacheNameByKey.get(dedupKey);
    if (existing) {
      cacheNameBySlicerId.set(slicer.id, existing);
      continue;
    }

    const baseName = `Slicer_${slicer.fieldName.replace(/[^A-Za-z0-9_]/gu, '_') || 'Field'}`;
    let cacheName = baseName;
    let suffix = 1;
    while (usedCacheNames.has(cacheName.toLowerCase())) {
      cacheName = `${baseName}_${suffix++}`;
    }
    usedCacheNames.add(cacheName.toLowerCase());
    cacheNameByKey.set(dedupKey, cacheName);
    cacheNameBySlicerId.set(slicer.id, cacheName);

    const pivotRefs = slicer.pivotIds
      .map(id => pivotsById.get(id))
      .filter((p): p is PivotTableDocument => p !== undefined)
      .map(p => `<pivotTable tabId="${document.sheets.findIndex(s => s.id === p.target.sheetId) + 1}" name="${escapeAttribute(p.name)}"/>`)
      .join('');

    const firstPivotId = slicer.pivotIds.find(id => pivotInfoByPivotId.has(id));
    const pInfo = firstPivotId ? pivotInfoByPivotId.get(firstPivotId) : undefined;
    const pivotCacheId = pInfo?.cacheId ?? 1;
    const sharedLabels = pInfo?.sharedItemsByField.get(slicer.fieldName) ?? [];
    const selectedSet = slicer.selectedItems !== undefined ? new Set(slicer.selectedItems) : undefined;
    const anyMatched = selectedSet === undefined || sharedLabels.some(label => selectedSet.has(label));
    const itemEls = sharedLabels.map((label, idx) => {
      const isSelected = selectedSet === undefined || !anyMatched || selectedSet.has(label);
      return isSelected ? `<i x="${idx}" s="1"/>` : `<i x="${idx}"/>`;
    }).join('');
    const itemsXml = sharedLabels.length > 0
      ? `<items count="${sharedLabels.length}">${itemEls}</items>`
      : '';

    const customListAttr = slicer.useCustomLists === false ? ' customListSort="0"' : '';
    const cacheNumber = caches.length + 1;
    const cacheXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ' +
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" ' +
      'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      `name="${escapeAttribute(cacheName)}" sourceName="${escapeAttribute(slicer.fieldName)}">` +
      `<pivotTables>${pivotRefs}</pivotTables>` +
      `<data><tabular pivotCacheId="${pivotCacheId}"${customListAttr}>${itemsXml}</tabular></data>` +
      '</slicerCacheDefinition>';

    caches.push({
      cacheNumber,
      cacheName,
      cachePath: `xl/slicerCaches/slicerCache${cacheNumber}.xml`,
      cacheXml,
    });
  }

  const slicersBySheet = new Map<DocumentId, SlicerDocument[]>();
  for (const slicer of list) {
    const arr = slicersBySheet.get(slicer.sheetId) ?? [];
    arr.push(slicer);
    slicersBySheet.set(slicer.sheetId, arr);
  }

  const sheetParts: ExportedSlicerSheetPart[] = [];
  const bySheetId = new Map<DocumentId, ExportedSlicerSheetPart>();
  let partNumber = 1;
  for (const [sheetId, sheetSlicers] of slicersBySheet.entries()) {
    const slicerEls = sheetSlicers.map(slicer => {
      const cacheName = cacheNameBySlicerId.get(slicer.id)!;
      const exportName = nameOverrides?.get(slicer.id) ?? slicer.name;
      const attrs: string[] = [
        `name="${escapeAttribute(exportName)}"`,
        `cache="${escapeAttribute(cacheName)}"`,
        `caption="${escapeAttribute(slicer.caption)}"`,
      ];
      if (slicer.showHeader === false) attrs.push('showCaption="0"');
      if (slicer.columns && slicer.columns > 1) attrs.push(`columnCount="${Math.floor(slicer.columns)}"`);
      if (slicer.style && slicer.style !== 'SlicerStyleLight1' && !slicer.style.startsWith('CustomSlicerStyle')) {
        attrs.push(`style="${escapeAttribute(slicer.style)}"`);
      }
      attrs.push('rowHeight="241300"');
      return `<slicer ${attrs.join(' ')}/>`;
    }).join('');

    const slicerXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ' +
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" ' +
      'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      slicerEls +
      '</slicers>';

    const part: ExportedSlicerSheetPart = {
      sheetId,
      partNumber,
      slicerPath: `xl/slicers/slicer${partNumber}.xml`,
      slicerXml,
      slicers: sheetSlicers,
    };
    sheetParts.push(part);
    bySheetId.set(sheetId, part);
    partNumber++;
  }

  return { caches, sheetParts, bySheetId };
}

export function buildSlicerGraphicFrameInnerXml(
  slicer: SlicerDocument,
  frameId: number,
  boundsEmu?: { readonly x: number; readonly y: number; readonly cx: number; readonly cy: number },
  exportName?: string,
): string {
  const name = exportName ?? slicer.name;
  const emuPerPx = 9525;
  const cx = boundsEmu?.cx ?? Math.max(emuPerPx, Math.round(slicer.anchor.width * emuPerPx));
  const cy = boundsEmu?.cy ?? Math.max(emuPerPx, Math.round(slicer.anchor.height * emuPerPx));
  const xfrmXml = boundsEmu
    ? `<xdr:xfrm><a:off x="${boundsEmu.x}" y="${boundsEmu.y}"/><a:ext cx="${boundsEmu.cx}" cy="${boundsEmu.cy}"/></xdr:xfrm>`
    : `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>`;
  const fallbackOff = boundsEmu ? `<a:off x="${boundsEmu.x}" y="${boundsEmu.y}"/>` : `<a:off x="0" y="0"/>`;
  const frameXml =
    `<xdr:graphicFrame macro="">` +
    `<xdr:nvGraphicFramePr><xdr:cNvPr id="${frameId}" name="${escapeAttribute(name)}"/>` +
    `<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
    xfrmXml +
    `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer">` +
    `<sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="${escapeAttribute(name)}"/>` +
    `</a:graphicData></a:graphic>` +
    `</xdr:graphicFrame>`;
  if (boundsEmu) return frameXml;

  return (
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">` +
    `<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">` +
    frameXml +
    `</mc:Choice>` +
    `<mc:Fallback>` +
    `<xdr:sp macro="" textlink="">` +
    `<xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr>` +
    `<xdr:spPr><a:xfrm>${fallbackOff}<a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
    `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/>` +
    `<a:p><a:r><a:rPr sz="1100"/><a:t>This shape represents a slicer. Slicers are supported in Excel 2010 or later.</a:t></a:r></a:p>` +
    `</xdr:txBody></xdr:sp>` +
    `</mc:Fallback>` +
    `</mc:AlternateContent>`
  );
}

export function buildSlicerGraphicFrameXml(slicer: SlicerDocument, frameId: number): string {
  const emuPerPx = 9525;
  const row0 = Math.max(0, slicer.anchor.row - 1);
  const col0 = Math.max(0, slicer.anchor.column - 1);
  const colOff = Math.round((slicer.anchor.offsetX ?? 0) * emuPerPx);
  const rowOff = Math.round((slicer.anchor.offsetY ?? 0) * emuPerPx);
  const cx = Math.max(emuPerPx, Math.round(slicer.anchor.width * emuPerPx));
  const cy = Math.max(emuPerPx, Math.round(slicer.anchor.height * emuPerPx));

  return (
    `<xdr:oneCellAnchor>` +
    `<xdr:from><xdr:col>${col0}</xdr:col><xdr:colOff>${colOff}</xdr:colOff>` +
    `<xdr:row>${row0}</xdr:row><xdr:rowOff>${rowOff}</xdr:rowOff></xdr:from>` +
    `<xdr:ext cx="${cx}" cy="${cy}"/>` +
    buildSlicerGraphicFrameInnerXml(slicer, frameId) +
    `<xdr:clientData/>` +
    `</xdr:oneCellAnchor>`
  );
}
