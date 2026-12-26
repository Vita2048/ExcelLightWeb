import { BlobReader, BlobWriter, TextReader, TextWriter, Uint8ArrayReader, ZipReader, ZipWriter } from '@zip.js/zip.js';
import { describe, expect, it } from 'vitest';
import {
  groupDrawings,
  insertConnector,
  insertPicture,
  insertShape,
  setShapePictureFill,
  updateDrawingMeta,
  updatePictureStyle,
  updateShapeStyle,
  updateShapeText,
} from '../../src/application/drawing-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { encodeBase64Bytes, type ConnectorObject, type PictureObject, type ShapeObject } from '../../src/core/drawing';
import { buildShapeSvgPaths } from '../../src/core/shape-geometry';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';
import { importXlsx, inspectXlsxExport, writeXlsx } from '../../src/persistence/xlsx';
import { exchangeCodes } from '../../src/persistence/xlsx/xlsx-report';
import { makeTestJpegBytes, makeTestPngBytes, makeTestWebpLosslessBytes } from '../unit/drawings.test';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

async function readZipEntries(blob: Blob): Promise<Map<string, Uint8Array>> {
  const reader = new ZipReader(new BlobReader(blob), { useWebWorkers: false });
  const map = new Map<string, Uint8Array>();
  try {
    for await (const entry of reader.getEntriesGenerator()) {
      if (entry.directory) continue;
      const chunks: Uint8Array[] = [];
      let total = 0;
      await entry.getData(new WritableStream<Uint8Array>({
        write(chunk) {
          chunks.push(chunk);
          total += chunk.byteLength;
        },
      }));
      const out = new Uint8Array(total);
      let off = 0;
      for (const c of chunks) {
        out.set(c, off);
        off += c.byteLength;
      }
      map.set(entry.filename, out);
    }
  } finally {
    await reader.close();
  }
  return map;
}

async function readZipTextMap(blob: Blob): Promise<Map<string, string>> {
  const reader = new ZipReader(new BlobReader(blob), { useWebWorkers: false });
  const map = new Map<string, string>();
  try {
    for await (const entry of reader.getEntriesGenerator()) {
      if (entry.directory || !entry.filename.endsWith('.xml') && !entry.filename.endsWith('.rels')) continue;
      map.set(entry.filename, await entry.getData(new TextWriter()));
    }
  } finally {
    await reader.close();
  }
  return map;
}

async function buildCustomXlsx(parts: Record<string, string | Uint8Array>): Promise<Blob> {
  const writer = new ZipWriter(new BlobWriter('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'), {
    useWebWorkers: false,
    zip64: false,
  });
  for (const [name, payload] of Object.entries(parts)) {
    if (typeof payload === 'string') {
      await writer.add(name, new TextReader(payload));
    } else {
      await writer.add(name, new Uint8ArrayReader(payload));
    }
  }
  return writer.close();
}

const baseContentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Default Extension="png" ContentType="image/png"/>' +
  '<Default Extension="svg" ContentType="image/svg+xml"/>' +
  '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
  '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
  '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
  '</Types>';

const baseStyles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>';

const baseWorkbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>';

const baseSheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  '<sheetData>' +
  '<row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c><c r="B1" t="inlineStr"><is><t>Value</t></is></c></row>' +
  '<row r="2"><c r="A2" t="inlineStr"><is><t>Alpha</t></is></c><c r="B2"><v>42</v></c></row>' +
  '</sheetData><drawing r:id="rId1"/></worksheet>';

const baseSheetRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' +
  '</Relationships>';

describe('OOXML XLSX drawings & media interchange (xl/drawings/ + xl/media/*)', () => {
  it('round-trips pictures (PNG/JPEG/WebP/SVG), shapes, text boxes, custom paths, connectors, and grouped drawings cleanly', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const session = new WorkbookSession(base, { makeId });

    const pngBytes = makeTestPngBytes(120, 80);
    const jpegBytes = makeTestJpegBytes(96, 64);
    const webpBytes = makeTestWebpLosslessBytes(64, 48);
    const svgBytes = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="80" height="40"><rect width="80" height="40" fill="#4EA1FF"/></svg>');

    // 1. PNG picture with crop, border, opacity, rotation, flip, altText, hyperlink (moveAndSize)
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/png', dataBase64: encodeBase64Bytes(pngBytes), fileName: 'hero.png' },
      placement: { sheetId, row: 2, column: 2, offsetX: 10, offsetY: 6, width: 180, height: 120, mode: 'moveAndSize', rotation: 15, flipH: true },
      altText: 'Hero banner',
    }, makeId));
    const pngPicId = session.active.drawings!.at(-1)!.id;
    session.execute(updatePictureStyle(session.capture(), pngPicId, {
      crop: { top: 0.1, right: 0.05, bottom: 0.15, left: 0.05 },
      border: { colorRgb: 'FF6B35', width: 2.5, dash: 'dash' },
      opacity: 0.85,
      effects: {
        shadow: 'outer-br',
        glow: { colorRgb: '4EA1FF', size: 8 },
        softEdges: 2.5,
        bevel: 'soft-round',
        rotation3d: 'iso-left-down',
      },
    }));
    session.execute(updateDrawingMeta(session.capture(), pngPicId, {
      hyperlink: { target: 'https://example.com/docs', tooltip: 'Open docs' },
    }));

    // 2. Duplicate PNG reference (should deduplicate xl/media/image1.png) + moveOnly anchor
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/png', dataBase64: encodeBase64Bytes(pngBytes), fileName: 'hero.png' },
      placement: { sheetId, row: 4, column: 5, width: 90, height: 60, mode: 'moveOnly', flipV: true },
    }, makeId));

    // 3. JPEG, WebP, SVG pictures (freeFloating / absoluteAnchor)
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/jpeg', dataBase64: encodeBase64Bytes(jpegBytes), fileName: 'photo.jpg' },
      placement: { sheetId, row: 6, column: 2, width: 120, height: 80, mode: 'freeFloating' },
    }, makeId));
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/webp', dataBase64: encodeBase64Bytes(webpBytes), fileName: 'badge.webp' },
      placement: { sheetId, row: 8, column: 2, width: 80, height: 60 },
    }, makeId));
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/svg+xml', dataBase64: encodeBase64Bytes(svgBytes), fileName: 'vector.svg' },
      placement: { sheetId, row: 10, column: 2, width: 100, height: 50 },
    }, makeId));

    // 4. Preset Shape with multi-run rich text, padding, alignment, adjustments, fill, and outline
    session.execute(insertShape(session.capture(), {
      preset: 'roundRect',
      placement: { sheetId, row: 2, column: 7, offsetX: 12, offsetY: 4, width: 200, height: 100, rotation: 30 },
      fill: { kind: 'solid', colorRgb: '2F5597' },
      outline: { colorRgb: 'FFD966', width: 2, dash: 'roundDot' },
      adjustments: { adj1: 0.25 },
      text: 'Title\nSub',
      textStyle: { align: 'left', verticalAlign: 'top', padding: { top: 8, right: 10, bottom: 8, left: 10 } },
    }, makeId));
    const roundRectId = session.active.drawings!.at(-1)!.id;
    session.execute(updateShapeStyle(session.capture(), roundRectId, {
      textStyle: { transform: 'arch-up' },
      effects: { shadow: 'persp-below', reflection: 'half-4pt', bevel: 'circle' },
    }));
    session.execute(updateShapeText(session.capture(), roundRectId, 'Title\nSub', undefined, [
      { text: 'Title', style: { fontFamily: 'Calibri', fontSize: 14, bold: true, colorRgb: 'FFFFFF' } },
      { text: '\n' },
      { text: 'Sub', style: { fontFamily: 'Arial', fontSize: 10, italic: true, underline: true, colorRgb: 'FFD966' } },
    ]));

    // 5. Text Box (txBox="1")
    session.execute(insertShape(session.capture(), {
      preset: 'textBox',
      placement: { sheetId, row: 7, column: 7, width: 160, height: 60 },
      text: 'Callout Note',
      textStyle: { fontFamily: 'Segoe UI', fontSize: 12, bold: true, colorRgb: 'F3F4F6', align: 'center', verticalAlign: 'middle' },
    }, makeId));

    // 6. Custom geometry shape (<a:custGeom>) + picture fill
    session.execute(insertShape(session.capture(), {
      preset: 'freeformShape',
      placement: { sheetId, row: 11, column: 7, width: 140, height: 90 },
    }, makeId));
    const customShapeId = session.active.drawings!.at(-1)!.id;
    session.execute(updateShapeStyle(session.capture(), customShapeId, {
      customPaths: [{
        closed: true,
        points: [
          { x: 0, y: 0.5, kind: 'line' },
          { x: 0.5, y: 0, kind: 'line' },
          { x: 1, y: 0.5, kind: 'cubic', cp1: { x: 0.8, y: 0 }, cp2: { x: 1, y: 0.2 } },
          { x: 0.5, y: 1, kind: 'line' },
        ],
      }],
    }));
    session.execute(setShapePictureFill(session.capture(), [customShapeId], {
      mimeType: 'image/png',
      dataBase64: encodeBase64Bytes(pngBytes),
      fileName: 'fill.png',
    }, makeId));

    // 7. Flipped elbow connector with arrowheads & outline
    session.execute(insertConnector(session.capture(), {
      routing: 'elbow',
      placement: { sheetId, row: 15, column: 4, width: 150, height: 80 },
      startPoint: { x: 1, y: 1 },
      endPoint: { x: 0, y: 0 },
      startArrow: 'oval',
      endArrow: 'stealth',
      outline: { colorRgb: '00B050', width: 2, dash: 'dashDot' },
    }, makeId));

    // 8. Grouped shapes (<xdr:grpSp>)
    session.execute(insertShape(session.capture(), {
      preset: 'ellipse',
      placement: { sheetId, row: 18, column: 2, width: 80, height: 80 },
      fill: { kind: 'solid', colorRgb: 'C00000' },
    }, makeId));
    const g1 = session.active.drawings!.at(-1)!.id;
    session.execute(insertShape(session.capture(), {
      preset: 'diamond',
      placement: { sheetId, row: 18, column: 4, width: 70, height: 70 },
      fill: { kind: 'none' },
      outline: { colorRgb: '7030A0', width: 3 },
    }, makeId));
    const g2 = session.active.drawings!.at(-1)!.id;
    session.execute(groupDrawings(session.capture(), [g1, g2], makeId));

    const exportReport = inspectXlsxExport(session.active);
    expect(exportReport.has(exchangeCodes.pictures)).toBe(false);
    expect(exportReport.has(exchangeCodes.drawings)).toBe(false);
    expect(exportReport.issues.find(i => i.code === exchangeCodes.omittedObjects)?.detail).not.toContain('drawings');

    const { blob } = await writeXlsx(session.active);
    const entries = await readZipEntries(blob);
    const texts = await readZipTextMap(blob);

    expect(entries.has('xl/drawings/drawing1.xml')).toBe(true);
    expect(entries.has('xl/drawings/_rels/drawing1.xml.rels')).toBe(true);
    expect(texts.get('[Content_Types].xml')).toContain('application/vnd.openxmlformats-officedocument.drawing+xml');
    expect(texts.get('[Content_Types].xml')).toContain('Extension="png"');
    expect(texts.get('[Content_Types].xml')).toContain('Extension="jpg"');
    expect(texts.get('[Content_Types].xml')).toContain('Extension="webp"');
    expect(texts.get('[Content_Types].xml')).toContain('Extension="svg"');
    expect(texts.get('xl/worksheets/sheet1.xml')).toContain('<drawing r:id="rId1"/>');

    // Deduplication: 2 pictures + 1 shape fill use the exact same PNG asset -> only 1 PNG + 1 JPEG + 1 WebP + 1 SVG = 4 media entries
    const mediaKeys = [...entries.keys()].filter(k => k.startsWith('xl/media/'));
    expect(mediaKeys).toHaveLength(4);

    // Re-import and verify round-trip fidelity
    const { document: reimported, report: importReport } = await importXlsx(blob);
    expect(() => validateWorkbook(reimported)).not.toThrow();
    expect(importReport.has(exchangeCodes.drawings)).toBe(false);
    expect(importReport.has(exchangeCodes.pictures)).toBe(false);
    expect(reimported.drawings).toHaveLength(11);
    expect(reimported.media).toHaveLength(4);

    const impHero = reimported.drawings!.find(d => d.kind === 'picture' && d.altText === 'Hero banner') as PictureObject;
    expect(impHero).toBeDefined();
    expect(impHero.placement.mode).toBe('moveAndSize');
    expect(impHero.placement.rotation).toBeCloseTo(15, 1);
    expect(impHero.placement.flipH).toBe(true);
    expect(impHero.crop).toEqual({ top: 0.1, right: 0.05, bottom: 0.15, left: 0.05 });
    expect(impHero.border).toEqual({ colorRgb: 'FF6B35', width: 2.5, dash: 'dash' });
    expect(impHero.opacity).toBeCloseTo(0.85, 2);
    expect(impHero.effects).toEqual({
      shadow: 'outer-br',
      glow: { colorRgb: '4EA1FF', size: 8 },
      softEdges: 2.5,
      bevel: 'soft-round',
      rotation3d: 'iso-left-down',
      format3d: {
        cameraPreset: 'iso-left-down',
        lightDir: 't',
        lightRig: 'threePt',
        topBevel: {
          preset: 'soft-round',
          widthPt: 6,
          heightPt: 2,
        },
      },
    });
    expect(impHero.hyperlink).toEqual({ target: 'https://example.com/docs', tooltip: 'Open docs' });

    const impMoveOnly = reimported.drawings!.find(d => d.kind === 'picture' && d.placement.mode === 'moveOnly') as PictureObject;
    expect(impMoveOnly.placement.flipV).toBe(true);

    const impFree = reimported.drawings!.find(d => d.kind === 'picture' && d.placement.mode === 'freeFloating') as PictureObject;
    expect(impFree.placement.row).toBe(6);

    const impRoundRect = reimported.drawings!.find(d => d.kind === 'shape' && d.preset === 'roundRect') as ShapeObject;
    expect(impRoundRect.fill).toEqual({ kind: 'solid', colorRgb: '2F5597' });
    expect(impRoundRect.outline).toEqual({ colorRgb: 'FFD966', width: 2, dash: 'roundDot' });
    expect(impRoundRect.adjustments?.adj1).toBeCloseTo(0.25, 2);
    expect(impRoundRect.text).toBe('Title\nSub');
    expect(impRoundRect.textStyle?.align).toBe('left');
    expect(impRoundRect.textStyle?.verticalAlign).toBe('top');
    expect(impRoundRect.textStyle?.padding).toEqual({ top: 8, right: 10, bottom: 8, left: 10 });
    expect(impRoundRect.textStyle?.transform).toBe('arch-up');
    expect(impRoundRect.effects).toEqual({
      shadow: 'persp-below',
      reflection: 'half-4pt',
      bevel: 'circle',
      format3d: {
        lightDir: 't',
        lightRig: 'threePt',
        topBevel: {
          preset: 'circle',
          widthPt: 6,
          heightPt: 2,
        },
      },
    });
    expect(impRoundRect.textRuns).toHaveLength(3);
    expect(impRoundRect.textRuns![0]!.style?.bold).toBe(true);
    expect(impRoundRect.textRuns![2]!.style?.italic).toBe(true);
    expect(impRoundRect.textRuns![2]!.style?.underline).toBe(true);

    const impTextBox = reimported.drawings!.find(d => d.kind === 'shape' && d.preset === 'textBox') as ShapeObject;
    expect(impTextBox.text).toBe('Callout Note');
    expect(impTextBox.textStyle?.fontFamily).toBe('Segoe UI');

    const impCustom = reimported.drawings!.find(d => d.kind === 'shape' && d.preset === 'freeformShape') as ShapeObject;
    expect(impCustom.customPaths).toHaveLength(1);
    expect(impCustom.customPaths![0]!.closed).toBe(true);
    expect(impCustom.customPaths![0]!.points[2]!.kind).toBe('cubic');
    expect(impCustom.fill?.kind).toBe('picture');

    const impConn = reimported.drawings!.find(d => d.kind === 'connector') as ConnectorObject;
    expect(impConn.routing).toBe('elbow');
    expect(impConn.startPoint).toEqual({ x: 1, y: 1 });
    expect(impConn.endPoint).toEqual({ x: 0, y: 0 });
    expect(impConn.placement.flipH).toBeUndefined();
    expect(impConn.placement.flipV).toBeUndefined();
    expect(impConn.startArrow).toBe('oval');
    expect(impConn.endArrow).toBe('stealth');
    expect(impConn.outline).toEqual({ colorRgb: '00B050', width: 2, dash: 'dashDot' });

    const grouped = reimported.drawings!.filter(d => d.groupId !== undefined);
    expect(grouped).toHaveLength(2);
    expect(grouped[0]!.groupId).toBe(grouped[1]!.groupId);
  });

  it('resolves DrawingML <a:schemeClr> with tint/shade/lumMod/lumOff against xl/theme/theme1.xml and sanitizes imported SVGs', async () => {
    const customTheme = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Custom">' +
      '<a:themeElements><a:clrScheme name="Custom">' +
      '<a:dk1><a:srgbClr val="111111"/></a:dk1>' +
      '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
      '<a:dk2><a:srgbClr val="222222"/></a:dk2>' +
      '<a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>' +
      '<a:accent1><a:srgbClr val="3366CC"/></a:accent1>' +
      '<a:accent2><a:srgbClr val="CC3300"/></a:accent2>' +
      '<a:accent3><a:srgbClr val="00AA44"/></a:accent3>' +
      '<a:accent4><a:srgbClr val="FF9900"/></a:accent4>' +
      '<a:accent5><a:srgbClr val="9933CC"/></a:accent5>' +
      '<a:accent6><a:srgbClr val="009999"/></a:accent6>' +
      '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>' +
      '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>' +
      '</a:clrScheme></a:themeElements></a:theme>';

    const wbRelsWithTheme = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' +
      '</Relationships>';

    const dirtySvg = '<svg xmlns="http://www.w3.org/2000/svg" width="60" height="40" onload="alert(1)">' +
      '<script>alert("xss")</script>' +
      '<foreignObject width="10" height="10"><div>x</div></foreignObject>' +
      '<a href="https://evil.example"><rect width="60" height="40" fill="#123456"/></a></svg>';

    const drawingXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Themed Box"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="990600"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill>' +
      '<a:ln w="19050"><a:solidFill><a:schemeClr val="accent2"><a:shade val="75000"/></a:schemeClr></a:solidFill></a:ln>' +
      '</xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:oneCellAnchor>' +
      '<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:ext cx="571500" cy="381000"/>' +
      '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="Vector"/><xdr:cNvPicPr/></xdr:nvPicPr>' +
      '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
      '<xdr:spPr><a:xfrm><a:off x="2743200" y="0"/><a:ext cx="571500" cy="381000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>' +
      '</xdr:wsDr>';

    const drawingRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.svg"/>' +
      '</Relationships>';

    const blob = await buildCustomXlsx({
      '[Content_Types].xml': baseContentTypes,
      'xl/workbook.xml': baseWorkbook,
      'xl/_rels/workbook.xml.rels': wbRelsWithTheme,
      'xl/styles.xml': baseStyles,
      'xl/theme/theme1.xml': customTheme,
      'xl/worksheets/sheet1.xml': baseSheet,
      'xl/worksheets/_rels/sheet1.xml.rels': baseSheetRels,
      'xl/drawings/drawing1.xml': drawingXml,
      'xl/drawings/_rels/drawing1.xml.rels': drawingRels,
      'xl/media/image1.svg': dirtySvg,
    });

    const { document, report } = await importXlsx(blob);
    expect(report.has(exchangeCodes.drawings)).toBe(false);
    expect(document.drawings).toHaveLength(2);

    const box = document.drawings![0]! as ShapeObject;
    expect(box.fill?.kind).toBe('solid');
    // accent1 (#3366CC) lightened 40% (lumMod=0.6, lumOff=0.4) -> #85A3E0
    expect(box.fill?.colorRgb).toBe('85A3E0');
    // accent2 (#CC3300) shaded 75% -> #992600
    expect(box.outline?.colorRgb).toBe('992600');

    const svgAsset = document.media![0]!;
    expect(svgAsset.mimeType).toBe('image/svg+xml');
    const decodedSvg = new TextDecoder().decode(Uint8Array.from(atob(svgAsset.dataBase64), c => c.charCodeAt(0)));
    expect(decodedSvg).not.toContain('<script');
    expect(decodedSvg).not.toContain('onload=');
    expect(decodedSvg).not.toContain('<foreignObject');
    expect(decodedSvg).not.toContain('https://evil.example');
  });

  it('coexists cleanly with charts in the same drawing part and with comments/VML + hyperlinks on export', async () => {
    const drawingWithChartAndShape = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<xdr:twoCellAnchor editAs="oneCell">' +
      '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1"/>' +
      '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Badge"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="990600"/></a:xfrm>' +
      '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4EA1FF"/></a:solidFill></xdr:spPr>' +
      '</xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>';

    const chart1 = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>' +
      '<c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$2</c:f></c:strRef></c:cat>' +
      '<c:val><c:numRef><c:f>Sheet1!$B$2:$B$2</c:f></c:numRef></c:val></c:ser>' +
      '</c:barChart></c:plotArea></c:chart></c:chartSpace>';

    const drawingRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>' +
      '</Relationships>';

    const wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';

    const mixedBlob = await buildCustomXlsx({
      '[Content_Types].xml': baseContentTypes,
      'xl/workbook.xml': baseWorkbook,
      'xl/_rels/workbook.xml.rels': wbRels,
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': baseSheet,
      'xl/worksheets/_rels/sheet1.xml.rels': baseSheetRels,
      'xl/drawings/drawing1.xml': drawingWithChartAndShape,
      'xl/drawings/_rels/drawing1.xml.rels': drawingRels,
      'xl/charts/chart1.xml': chart1,
    });

    const { document: mixedDoc, report } = await importXlsx(mixedBlob);
    expect(report.has(exchangeCodes.charts)).toBe(false);
    expect(report.has(exchangeCodes.drawings)).toBe(false);
    expect(mixedDoc.charts).toHaveLength(1);
    expect(mixedDoc.drawings).toHaveLength(1);
    expect(mixedDoc.drawings![0]!.name).toBe('Badge');

    // Now export a sheet that has comments + hyperlinks + drawings simultaneously
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const withAll: WorkbookDocument = {
      ...base,
      sheets: [{
        ...sheet,
        comments: [{ row: 1, column: 1, author: 'Alice', text: 'Note here' }],
        hyperlinks: [{ row: 2, column: 1, target: 'https://example.com' }],
      }],
    };
    const session = new WorkbookSession(withAll, { makeId });
    session.execute(insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId: sheet.id, row: 2, column: 3, width: 100, height: 50 },
      text: 'Coexist',
    }, makeId));

    const { blob: exported } = await writeXlsx(session.active);
    const exportedText = await readZipTextMap(exported);
    const sheetXml = exportedText.get('xl/worksheets/sheet1.xml')!;
    const sheetRels = exportedText.get('xl/worksheets/_rels/sheet1.xml.rels')!;

    // Verify ECMA-376 element order: hyperlinks -> drawing -> legacyDrawing
    const hIdx = sheetXml.indexOf('<hyperlinks>');
    const dIdx = sheetXml.indexOf('<drawing r:id="rId3"/>');
    const lIdx = sheetXml.indexOf('<legacyDrawing r:id="rId1"/>');
    expect(hIdx).toBeGreaterThan(-1);
    expect(dIdx).toBeGreaterThan(hIdx);
    expect(lIdx).toBeGreaterThan(dIdx);

    expect(sheetRels).toContain('Id="rId1"');
    expect(sheetRels).toContain('Id="rId2"');
    expect(sheetRels).toContain('Id="rId3"');
    expect(sheetRels).toContain('Id="rId4"');

    const { document: roundTripped } = await importXlsx(exported);
    expect(roundTripped.sheets[0]!.comments).toHaveLength(1);
    expect(roundTripped.sheets[0]!.hyperlinks).toHaveLength(1);
    expect(roundTripped.drawings).toHaveLength(1);
  });

  it('maps Excel preset bevels, orthographicFront camera, glow, shadow, softEdge, and WordArt text warp without false warnings', async () => {
    const wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';

    const drawingPresets = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Styled Pic"/><xdr:cNvPicPr/></xdr:nvPicPr>' +
      '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="1143000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:effectLst>' +
      '<a:glow rad="228600"><a:schemeClr val="accent1"/></a:glow>' +
      '<a:outerShdw blurRad="381000" dist="292100" dir="5400000" sx="-80000" sy="-18000"><a:srgbClr val="000000"/></a:outerShdw>' +
      '<a:softEdge rad="63500"/>' +
      '</a:effectLst>' +
      '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="contrasting" dir="t"><a:rot lat="0" lon="0" rev="3000000"/></a:lightRig></a:scene3d>' +
      '<a:sp3d contourW="7620"><a:bevelT w="95250" h="31750"/></a:sp3d>' +
      '</xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Beveled Arrow"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="990600"/></a:xfrm>' +
      '<a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom>' +
      '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
      '<a:sp3d><a:bevelT w="152400" h="50800" prst="softRound"/></a:sp3d></xdr:spPr>' +
      '<xdr:txBody><a:bodyPr anchor="ctr"><a:prstTxWarp prst="textArchUp"/></a:bodyPr><a:p><a:r><a:t>Go</a:t></a:r></a:p></xdr:txBody>' +
      '</xdr:sp><xdr:clientData/></xdr:twoCellAnchor>' +
      '</xdr:wsDr>';

    const drawingRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>' +
      '</Relationships>';

    const blob = await buildCustomXlsx({
      '[Content_Types].xml': baseContentTypes,
      'xl/workbook.xml': baseWorkbook,
      'xl/_rels/workbook.xml.rels': wbRels,
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': baseSheet,
      'xl/worksheets/_rels/sheet1.xml.rels': baseSheetRels,
      'xl/drawings/drawing1.xml': drawingPresets,
      'xl/drawings/_rels/drawing1.xml.rels': drawingRels,
      'xl/media/image1.png': makeTestPngBytes(60, 40),
    });

    const { document, report } = await importXlsx(blob);
    expect(report.has(exchangeCodes.drawings)).toBe(false);
    expect(document.drawings).toHaveLength(2);

    const pic = document.drawings![0]! as PictureObject;
    expect(pic.effects).toMatchObject({
      shadow: 'persp-below',
      glow: { colorRgb: '4472C4', size: 18 },
      softEdges: 5,
      bevel: 'circle',
      format3d: {
        topBevel: { preset: 'circle', widthPt: 7.5, heightPt: 2.5 },
        contourW: 0.6,
        lightRig: 'contrasting',
        lightDir: 't',
        lightAngle: 50,
      },
    });

    const arrow = document.drawings![1]! as ShapeObject;
    expect(arrow.effects).toMatchObject({
      bevel: 'soft-round',
      format3d: {
        topBevel: { preset: 'soft-round', widthPt: 12, heightPt: 4 },
        lightRig: 'threePt',
        lightDir: 't',
      },
    });
    expect(arrow.textStyle?.transform).toBe('arch-up');
  });

  it('reports unsupported drawing constructs (SmartArt, EMF media, ActiveX) under exchangeCodes.drawings', async () => {
    const wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';

    const drawingUnsupported = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="3D Box"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:sp3d extrusionH="190500" prstMaterial="metal"><a:bevelT prst="circle"/></a:sp3d></xdr:spPr>' +
      '<xdr:txBody><a:bodyPr><a:prstTxWarp prst="textArchUp"/></a:bodyPr><a:p><a:r><a:t>WordArt</a:t></a:r></a:p></xdr:txBody>' +
      '</xdr:sp><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="SmartArt"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="Metafile"/><xdr:cNvPicPr/></xdr:nvPicPr>' +
      '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>' +
      '</xdr:wsDr>';

    const drawingRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.emf"/>' +
      '</Relationships>';

    const blob = await buildCustomXlsx({
      '[Content_Types].xml': baseContentTypes,
      'xl/workbook.xml': baseWorkbook,
      'xl/_rels/workbook.xml.rels': wbRels,
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': baseSheet,
      'xl/worksheets/_rels/sheet1.xml.rels': baseSheetRels,
      'xl/drawings/drawing1.xml': drawingUnsupported,
      'xl/drawings/_rels/drawing1.xml.rels': drawingRels,
      'xl/media/image1.emf': new Uint8Array([1, 0, 0, 0]),
      'xl/diagrams/data1.xml': '<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"/>',
      'xl/activeX/activeX1.xml': '<ax:ocx xmlns:ax="http://schemas.microsoft.com/office/2006/activeX"/>',
    });

    const { document, report } = await importXlsx(blob);
    expect(report.has(exchangeCodes.drawings)).toBe(true);
    expect(report.has(exchangeCodes.pictures)).toBe(false);
    // The 3D/WordArt shape itself still imports with its base geometry/text while flagging the unsupported effects
    expect(document.drawings).toHaveLength(1);
    expect(document.drawings![0]!.name).toBe('3D Box');
  });

  it('honors <xdr:from>/<xdr:to> bounds over stale <a:xfrm><a:ext> for moveAndSize twoCellAnchor shapes and preserves <a:xfrm><a:ext> for oneCellAnchor', async () => {
    const drawingXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Arrow: Right 1"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3302000" cy="2286000"/></a:xfrm>' +
      '<a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:oneCellAnchor>' +
      '<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:ext cx="984250" cy="939800"/>' +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Cross 2"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="984250" cy="939800"/></a:xfrm>' +
      '<a:prstGeom prst="plus"><a:avLst><a:gd name="adj" fmla="val 37195"/></a:avLst></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>' +
      '</xdr:wsDr>';

    const wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';

    const blob = await buildCustomXlsx({
      '[Content_Types].xml': baseContentTypes,
      'xl/workbook.xml': baseWorkbook,
      'xl/_rels/workbook.xml.rels': wbRels,
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': baseSheet,
      'xl/worksheets/_rels/sheet1.xml.rels': baseSheetRels,
      'xl/drawings/drawing1.xml': drawingXml,
    });

    const { document } = await importXlsx(blob);
    const arrow = document.drawings!.find(d => d.name === 'Arrow: Right 1')!;
    const cross = document.drawings!.find(d => d.name === 'Cross 2')!;
    // moveAndSize twoCellAnchor uses <xdr:from>→<xdr:to> cell span, not stale <a:xfrm><a:ext>
    expect(arrow.placement.width).not.toBeCloseTo(3302000 / 9525, 1);
    expect(arrow.placement.height).not.toBeCloseTo(2286000 / 9525, 1);
    expect(arrow.placement.width).toBeCloseTo(64, 1);
    expect(arrow.placement.height).toBeCloseTo(140, 1);
    // oneCellAnchor preserves exact <a:xfrm><a:ext> dimensions
    expect(cross.placement.width).toBeCloseTo(984250 / 9525, 1);
    expect(cross.placement.height).toBeCloseTo(939800 / 9525, 1);
    expect(cross.kind).toBe('shape');
    if (cross.kind === 'shape') {
      const path = buildShapeSvgPaths('plus', cross.placement.width, cross.placement.height, cross.adjustments).paths[0]!.d;
      // Extract x1, x2 (vertical arm) and y1, y2 (horizontal arm) from M 0 x1 L x1 x1 L x1 0 L x2 0 ... L w y2
      const pts = [...path.matchAll(/[ML]\s+([\d.]+)\s+([\d.]+)/g)].map(m => [Number(m[1]), Number(m[2])] as const);
      const vertArm = pts[3]![0] - pts[2]![0];
      const horizArm = pts[6]![1] - pts[5]![1];
      expect(Math.abs(vertArm - horizArm)).toBeLessThan(6);
    }
  });

  it('omits xml:space="preserve" on DrawingML <a:t> and starts shape cNvPr IDs at 2', async () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const withRichShape = {
      ...doc,
      drawings: [{
        id: makeId(),
        kind: 'shape' as const,
        name: 'Callout',
        preset: 'wedgeEllipseCallout' as const,
        placement: { sheetId, row: 2, column: 2, offsetX: 0, offsetY: 0, width: 220, height: 100 },
        text: 'This is my text',
        textRuns: [
          { text: 'This is my ' },
          { text: 'text', style: { bold: true, colorRgb: 'FF0000' } },
        ],
      }],
    };

    const { blob } = await writeXlsx(withRichShape);
    const rawParts = await readZipEntries(blob);
    const drawingXml = new TextDecoder().decode(rawParts.get('xl/drawings/drawing1.xml')!);
    expect(drawingXml).not.toContain('<a:t xml:space="preserve">');
    expect(drawingXml).toContain('<a:t>This is my </a:t>');
    const ids = [...drawingXml.matchAll(/<(?:xdr|xdr14):cNvPr id="(\d+)"/gu)].map(m => Number(m[1]));
    expect(ids.length).toBeGreaterThan(0);
    expect(Math.min(...ids)).toBeGreaterThanOrEqual(2);
  });

  it('computes twoCellAnchor end markers using the sheet default 96px column and 26px row sizes', async () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const withShape = {
      ...doc,
      drawings: [{
        id: makeId(),
        kind: 'shape' as const,
        name: 'Star',
        preset: 'star10' as const,
        placement: { sheetId, row: 1, column: 1, offsetX: 0, offsetY: 0, width: 215, height: 100 },
      }],
    };
    const { blob } = await writeXlsx(withShape);
    const rawParts = await readZipEntries(blob);
    const drawingXml = new TextDecoder().decode(rawParts.get('xl/drawings/drawing1.xml')!);
    // 215 / 96 = 2.239 -> to col 2; 100 / 26 = 3.846 -> to row 3
    expect(drawingXml).toContain('<xdr:to><xdr:col>2</xdr:col>');
    expect(drawingXml).toContain('<xdr:row>3</xdr:row>');
  });

  it('clamps stale colOff/rowOff to cell bounds and preserves explicit customWidth columns beyond usedMaxColumn', async () => {
    const sheetWithCols = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetFormatPr defaultRowHeight="14.5"/>' +
      '<cols><col min="12" max="14" width="13.54296875" customWidth="1"/></cols>' +
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Only A1</t></is></c></row></sheetData>' +
      '<drawing r:id="rId1"/></worksheet>';

    const drawingXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>10</xdr:col><xdr:colOff>482600</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>11</xdr:col><xdr:colOff>2006600</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>500000</xdr:rowOff></xdr:to>' +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Clamped Scroll"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2133600" cy="1438275"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>' +
      '</xdr:wsDr>';

    const wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';

    const blob = await buildCustomXlsx({
      '[Content_Types].xml': baseContentTypes,
      'xl/workbook.xml': baseWorkbook,
      'xl/_rels/workbook.xml.rels': wbRels,
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': sheetWithCols,
      'xl/worksheets/_rels/sheet1.xml.rels': baseSheetRels,
      'xl/drawings/drawing1.xml': drawingXml,
    });

    const { document } = await importXlsx(blob);
    const sheet = document.sheets[0]!;
    const expectedColW = 13.54296875 * 7 + 5;
    const expectedRowH = 14.5 / 0.75;

    // Explicit customWidth columns 12..14 beyond A1 (usedMaxColumn=1) must be preserved
    for (const colIdx of [12, 13, 14]) {
      const col = sheet.columns.find(c => c.index === colIdx);
      expect(col?.size).toBeCloseTo(expectedColW, 2);
    }

    // Stale colOff/rowOff must be clamped to the cell's width/height
    const shape = document.drawings!.find(d => d.name === 'Clamped Scroll')!;
    expect(shape.placement.column).toBe(11);
    expect(shape.placement.offsetX).toBeCloseTo(482600 / 9525, 1);
    // Right edge ends flush with the end of col 12 (0-based col 11):
    // from.x = col10_end + 482600/9525, to.x = col11_end + expectedColW
    // width = (64 - 482600/9525) + expectedColW
    expect(shape.placement.width).toBeCloseTo((64 - 482600 / 9525) + expectedColW, 1);
    // height = 2 rows + clamped rowOff (expectedRowH) = 3 * expectedRowH
    expect(shape.placement.height).toBeCloseTo(3 * expectedRowH, 1);
  });

  it('ignores theme-only xl/media parts and paired undecoded imgLayer originals while still warning on orphan media', async () => {
    const wbRelsWithTheme = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' +
      '</Relationships>';

    const themeXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office">' +
      '<a:themeElements><a:clrScheme name="Office">' +
      '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
      '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
      '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
      '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
      '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
      '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>' +
      '</a:clrScheme><a:fontScheme name="Office"/><a:fmtScheme name="Office"/></a:themeElements></a:theme>';

    const themeRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/themeTex.jpeg"/>' +
      '</Relationships>';

    const picWithImgLayerXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr>' +
      '<xdr:blipFill><a:blip r:embed="rId1"><a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}">' +
      '<a14:imgProps><a14:imgLayer r:embed="rId2"/></a14:imgProps></a:ext></a:extLst></a:blip>' +
      '<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>' +
      '</xdr:pic><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>';

    const drawingRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>' +
      '<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2007/relationships/hdphoto" Target="../media/hdphoto1.wdp"/>' +
      '</Relationships>';

    const cleanBlob = await buildCustomXlsx({
      '[Content_Types].xml': baseContentTypes,
      'xl/workbook.xml': baseWorkbook,
      'xl/_rels/workbook.xml.rels': wbRelsWithTheme,
      'xl/styles.xml': baseStyles,
      'xl/theme/theme1.xml': themeXml,
      'xl/theme/_rels/theme1.xml.rels': themeRels,
      'xl/worksheets/sheet1.xml': baseSheet,
      'xl/worksheets/_rels/sheet1.xml.rels': baseSheetRels,
      'xl/drawings/drawing1.xml': picWithImgLayerXml,
      'xl/drawings/_rels/drawing1.xml.rels': drawingRels,
      'xl/media/themeTex.jpeg': new Uint8Array([0xFF, 0xD8, 0xFF, 0xE0]),
      'xl/media/image1.png': makeTestPngBytes(10, 10),
      'xl/media/hdphoto1.wdp': new Uint8Array([0x49, 0x49, 0xBC, 0x01]),
    });

    const { document: cleanDoc, report: cleanReport } = await importXlsx(cleanBlob);
    expect(cleanReport.has(exchangeCodes.drawings)).toBe(false);
    expect(cleanDoc.drawings).toHaveLength(1);

    const orphanBlob = await buildCustomXlsx({
      '[Content_Types].xml': baseContentTypes,
      'xl/workbook.xml': baseWorkbook,
      'xl/_rels/workbook.xml.rels': wbRelsWithTheme,
      'xl/styles.xml': baseStyles,
      'xl/theme/theme1.xml': themeXml,
      'xl/theme/_rels/theme1.xml.rels': themeRels,
      'xl/worksheets/sheet1.xml': baseSheet,
      'xl/worksheets/_rels/sheet1.xml.rels': baseSheetRels,
      'xl/drawings/drawing1.xml': picWithImgLayerXml,
      'xl/drawings/_rels/drawing1.xml.rels': drawingRels,
      'xl/media/themeTex.jpeg': new Uint8Array([0xFF, 0xD8, 0xFF, 0xE0]),
      'xl/media/image1.png': makeTestPngBytes(10, 10),
      'xl/media/hdphoto1.wdp': new Uint8Array([0x49, 0x49, 0xBC, 0x01]),
      'xl/media/orphan.bin': new Uint8Array([1, 2, 3, 4]),
    });

    const { report: orphanReport } = await importXlsx(orphanBlob);
    expect(orphanReport.has(exchangeCodes.drawings)).toBe(true);
  });
});
