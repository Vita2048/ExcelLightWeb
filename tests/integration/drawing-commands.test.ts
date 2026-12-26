import { describe, expect, it } from 'vitest';
import { createChart } from '../../src/application/chart-commands';
import {
  compressPictures,
  convertShapePreset,
  deleteDrawing,
  deleteDrawings,
  duplicateDrawing,
  groupDrawings,
  insertConnector,
  insertPicture,
  insertShape,
  reorderDrawing,
  replacePictureMedia,
  resetPicture,
  setAllDrawingsHidden,
  setDefaultShapeStyle,
  setPictureInCell,
  setShapePictureFill,
  stepShapesFontSize,
  ungroupDrawings,
  updateConnector,
  updateDrawingMeta,
  updateDrawingPlacement,
  updateDrawingsPlacement,
  updatePictureStyle,
  updateShapeStyle,
  updateShapesStyle,
  updateShapesTextStyle,
  updateShapeText,
} from '../../src/application/drawing-commands';
import { changeSheet, editAxis } from '../../src/application/structure-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { encodeBase64Bytes, type ConnectorObject, type PictureObject, type ShapeObject } from '../../src/core/drawing';
import {
  buildSvgPathsFromCustomPaths,
  extractCustomPathsFromPreset,
  moveCustomPathVertex,
} from '../../src/core/shape-geometry';
import { applyStyleToTextRange, stepFontSizeInTextRange, updateTextPreservingRuns } from '../../src/core/shape-text-runs';
import { newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { sameAuthoredWorkbook } from '../../src/core/workbook-delta';
import { writeXlsx } from '../../src/persistence/xlsx/xlsx-export';
import { importXlsx } from '../../src/persistence/xlsx/xlsx-import';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { inspectXlsxExport } from '../../src/persistence/xlsx/xlsx-export';
import { exchangeCodes } from '../../src/persistence/xlsx/xlsx-report';
import { makeTestJpegBytes, makeTestPngBytes, makeTestWebpLosslessBytes } from '../unit/drawings.test';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function buildWorkbook(): { doc: WorkbookDocument; makeId: () => string } {
  const makeId = makeGuidFactory();
  const base = newWorkbook(makeId);
  const sheet = base.sheets[0]!;
  const cells: CellDocument[] = [
    { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Item' } },
    { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Value' } },
    { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Alpha' } },
    { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 42 } },
  ];
  return {
    doc: { ...base, sheets: [{ ...sheet, cells }] },
    makeId,
  };
}

describe('drawing commands, structural edits, native .exlt media persistence, and XLSX report', () => {
  it('supports insert, move/resize, style, reset, duplicate, z-order with charts, delete with media GC, and undo/redo', () => {
    const { doc, makeId } = buildWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    // Insert a chart first (zIndex = 1)
    session.execute(createChart(session.capture(), {
      chartType: 'clusteredColumn',
      source: { kind: 'range', formula: '=Sheet1!$A$1:$B$2' },
      placement: { sheetId, row: 1, column: 4, width: 300, height: 200 },
    }, makeId));

    // Insert PNG picture (zIndex = 2)
    const pngBase64 = encodeBase64Bytes(makeTestPngBytes(160, 80));
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/png', dataBase64: pngBase64, fileName: 'logo.png' },
      placement: { sheetId, row: 2, column: 2 },
    }, makeId));

    expect(session.active.drawings).toHaveLength(1);
    expect(session.active.media).toHaveLength(1);
    const pic = session.active.drawings![0]! as PictureObject;
    expect(pic.name).toBe('Picture 1');
    expect(pic.placement.width).toBe(160);
    expect(pic.placement.height).toBe(80);
    expect(pic.placement.zIndex).toBe(2);

    // Update placement & style
    session.execute(updateDrawingPlacement(session.capture(), pic.id, { width: 240, height: 120, mode: 'moveOnly' }));
    session.execute(updatePictureStyle(session.capture(), pic.id, {
      crop: { top: 0.1, right: 0.1, bottom: 0.1, left: 0.1 },
      border: { colorRgb: '4EA1FF', width: 2, dash: 'dash' },
      opacity: 0.75,
      altText: 'Company Logo',
    }));

    const styled = session.active.drawings![0]! as PictureObject;
    expect(styled.placement.width).toBe(240);
    expect(styled.placement.mode).toBe('moveOnly');
    expect(styled.opacity).toBe(0.75);
    expect(styled.border?.colorRgb).toBe('4EA1FF');
    expect(styled.altText).toBe('Company Logo');

    // Reset picture & size
    session.execute(resetPicture(session.capture(), pic.id, true));
    const reset = session.active.drawings![0]! as PictureObject;
    expect(reset.crop).toBeUndefined();
    expect(reset.border).toBeUndefined();
    expect(reset.opacity).toBeUndefined();
    expect(reset.placement.width).toBe(160);
    expect(reset.placement.height).toBe(80);

    // Duplicate reuses same mediaId
    session.execute(duplicateDrawing(session.capture(), pic.id, makeId));
    expect(session.active.drawings).toHaveLength(2);
    expect(session.active.media).toHaveLength(1);
    const pic2 = session.active.drawings![1]! as PictureObject;
    expect(pic2.name).toBe('Picture 2');
    expect(pic2.mediaId).toBe(pic.mediaId);
    expect(pic2.placement.zIndex).toBe(3);

    // Send pic2 to back (behind chart)
    session.execute(reorderDrawing(session.capture(), pic2.id, 'sendToBack'));
    expect(session.active.drawings![1]!.placement.zIndex).toBe(1);
    expect(session.active.charts![0]!.placement.zIndex).toBe(2);
    expect(session.active.drawings![0]!.placement.zIndex).toBe(3);

    // Delete pic1 -> media stays because pic2 references it
    session.execute(deleteDrawing(session.capture(), pic.id));
    expect(session.active.drawings).toHaveLength(1);
    expect(session.active.media).toHaveLength(1);

    // Delete pic2 -> unreferenced media is pruned
    session.execute(deleteDrawing(session.capture(), pic2.id));
    expect(session.active.drawings).toBeUndefined();
    expect(session.active.media).toBeUndefined();

    // Undo restores pic2 and its media
    expect(session.undo()).toBe(true);
    expect(session.active.drawings).toHaveLength(1);
    expect(session.active.media).toHaveLength(1);
    expect(session.redo()).toBe(true);
    expect(session.active.drawings).toBeUndefined();
  });

  it('adjusts drawings on axis edits, clones on sheet copy, and prunes media on sheet delete', () => {
    const { doc, makeId } = buildWorkbook();
    const sheet1 = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    const pngBase64 = encodeBase64Bytes(makeTestPngBytes(100, 100));
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/png', dataBase64: pngBase64 },
      placement: { sheetId: sheet1, row: 4, column: 3 },
    }, makeId));

    // Insert 2 rows above row 4 -> shifts to row 6
    session.execute(editAxis(session.capture(), sheet1, { axis: 'row', start: 2, count: 2, delete: false }));
    expect(session.active.drawings![0]!.placement.row).toBe(6);

    // Copy Sheet1 -> clones drawing reusing mediaId
    const copyResult = changeSheet(session.capture(), sheet1, { kind: 'place', before: '', copy: true }, makeId);
    session.execute(copyResult.command);
    expect(session.active.drawings).toHaveLength(2);
    expect(session.active.media).toHaveLength(1);
    expect(session.active.drawings![1]!.placement.sheetId).toBe(copyResult.active);

    // Delete copied sheet -> removes cloned drawing, retains original & media
    const delCopy = changeSheet(session.capture(), copyResult.active, { kind: 'delete' }, makeId);
    session.execute(delCopy.command);
    expect(session.active.drawings).toHaveLength(1);
    expect(session.active.media).toHaveLength(1);
  });

  it('round-trips PNG, JPEG, WebP, and sanitized SVG pictures losslessly in .exlt v1 and flags XLSX export', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheet1 = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    const dirtySvg = encodeBase64Bytes(new TextEncoder().encode(
      '<svg xmlns="http://www.w3.org/2000/svg" width="90" height="60"><script>alert(1)</script><rect width="90" height="60" fill="#4ea1ff"/></svg>',
    ));
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/png', dataBase64: encodeBase64Bytes(makeTestPngBytes(80, 40)), fileName: 'a.png' },
      placement: { sheetId: sheet1, row: 1, column: 1 },
    }, makeId));
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/jpeg', dataBase64: encodeBase64Bytes(makeTestJpegBytes(90, 50)), fileName: 'b.jpg' },
      placement: { sheetId: sheet1, row: 2, column: 2 },
    }, makeId));
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/webp', dataBase64: encodeBase64Bytes(makeTestWebpLosslessBytes(70, 35)), fileName: 'c.webp' },
      placement: { sheetId: sheet1, row: 3, column: 3 },
    }, makeId));
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/svg+xml', dataBase64: dirtySvg, fileName: 'd.svg' },
      placement: { sheetId: sheet1, row: 4, column: 4 },
      altText: 'Vector badge',
    }, makeId));

    // Verify stored SVG was sanitized
    const svgAsset = session.active.media!.find(m => m.mimeType === 'image/svg+xml')!;
    const svgText = new TextDecoder().decode(Uint8Array.from(atob(svgAsset.dataBase64), c => c.charCodeAt(0)));
    expect(svgText).not.toContain('<script');

    // Save & reload .exlt v1
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(sameAuthoredWorkbook(loaded, session.active)).toBe(true);
    expect(loaded.media).toHaveLength(4);
    expect(loaded.drawings).toHaveLength(4);

    // XLSX export now exports pictures cleanly without reporting pictures omission
    const report = inspectXlsxExport(session.active);
    expect(report.has(exchangeCodes.pictures)).toBe(false);
  });

  it('supports Place in Cell insertion, cell replacement, Place over Cells toggling, row-delete GC, and .exlt persistence', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheet1 = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    const png1 = encodeBase64Bytes(makeTestPngBytes(60, 40));
    const png2 = encodeBase64Bytes(makeTestPngBytes(80, 80));

    // Insert first picture in cell B3
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/png', dataBase64: png1 },
      placement: { sheetId: sheet1, row: 3, column: 2 },
      inCell: true,
    }, makeId));

    expect(session.active.drawings).toHaveLength(1);
    const first = session.active.drawings![0]! as PictureObject;
    expect(first.inCell).toBe(true);
    expect(first.placement.offsetX).toBe(0);
    expect(first.placement.offsetY).toBe(0);

    // Inserting another in-cell picture in the same cell replaces the previous one & prunes unused media
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/png', dataBase64: png2 },
      placement: { sheetId: sheet1, row: 3, column: 2 },
      inCell: true,
    }, makeId));

    expect(session.active.drawings).toHaveLength(1);
    expect(session.active.media).toHaveLength(1);
    const replaced = session.active.drawings![0]! as PictureObject;
    expect(replaced.id).not.toBe(first.id);
    expect(replaced.inCell).toBe(true);

    // Pop out to Place over Cells, then place back in cell D4
    session.execute(setPictureInCell(session.capture(), replaced.id, false));
    expect((session.active.drawings![0]! as PictureObject).inCell).toBeUndefined();

    session.execute(setPictureInCell(session.capture(), replaced.id, true, { row: 4, column: 4 }));
    expect((session.active.drawings![0]! as PictureObject).inCell).toBe(true);
    expect(session.active.drawings![0]!.placement.row).toBe(4);
    expect(session.active.drawings![0]!.placement.column).toBe(4);

    // Round-trip in .exlt v1 preserves inCell
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(sameAuthoredWorkbook(loaded, session.active)).toBe(true);
    expect((loaded.drawings![0]! as PictureObject).inCell).toBe(true);

    // Deleting row 4 removes the in-cell picture and prunes media
    session.execute(editAxis(session.capture(), sheet1, { axis: 'row', start: 4, count: 1, delete: true }));
    expect(session.active.drawings).toBeUndefined();
    expect(session.active.media).toBeUndefined();
  });

  it('persists adjustments/effects/decorative in .exlt v1 and executes replacePictureMedia and compressPictures atomically', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheet1 = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    const png1 = encodeBase64Bytes(makeTestPngBytes(160, 80));
    const png2 = encodeBase64Bytes(makeTestPngBytes(120, 60));

    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/png', dataBase64: png1, fileName: 'orig.png' },
      placement: { sheetId: sheet1, row: 2, column: 2 },
    }, makeId));
    const picId = session.active.drawings![0]!.id;

    session.execute(updatePictureStyle(session.capture(), picId, {
      decorative: true,
      crop: { top: 0.1, right: 0.1, bottom: 0.1, left: 0.1 },
      adjustments: { sharpness: 25, brightness: 20, saturation: 200, artisticEffect: 'marker' },
      effects: { shadow: 'outer-br', glow: { colorRgb: '4EA1FF', size: 8 }, bevel: 'circle' },
    }));

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(sameAuthoredWorkbook(loaded, session.active)).toBe(true);
    expect(loaded.drawings![0]!.decorative).toBe(true);
    expect((loaded.drawings![0]! as PictureObject).adjustments?.artisticEffect).toBe('marker');
    expect((loaded.drawings![0]! as PictureObject).effects?.glow?.colorRgb).toBe('4EA1FF');

    // Compress pictures replaces media and clears crop
    session.execute(compressPictures(session.capture(), [{
      drawingId: picId,
      media: { mimeType: 'image/png', dataBase64: png2 },
      clearCrop: true,
    }], makeId));
    expect((session.active.drawings![0]! as PictureObject).crop).toBeUndefined();
    expect(session.active.media).toHaveLength(1);
    expect(session.active.media![0]!.width).toBe(120);

    // Change Picture replaces media and prunes old asset
    const jpg = encodeBase64Bytes(makeTestJpegBytes(200, 100));
    session.execute(replacePictureMedia(session.capture(), picId, {
      mimeType: 'image/jpeg',
      dataBase64: jpg,
      fileName: 'replaced.jpg',
    }, makeId));
    expect(session.active.media).toHaveLength(1);
    expect(session.active.media![0]!.mimeType).toBe('image/jpeg');
    expect(session.active.drawings![0]!.decorative).toBe(true);

    // Reset Picture clears adjustments and effects
    session.execute(resetPicture(session.capture(), picId, false));
    expect((session.active.drawings![0]! as PictureObject).adjustments).toBeUndefined();
    expect((session.active.drawings![0]! as PictureObject).effects).toBeUndefined();
  });

  it('supports multi-picture placement updates, grouping/ungrouping with .exlt persistence, and batch delete', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheet1 = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    const png = encodeBase64Bytes(makeTestPngBytes(120, 60));

    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/png', dataBase64: png },
      placement: { sheetId: sheet1, row: 2, column: 2 },
    }, makeId));
    session.execute(insertPicture(session.capture(), {
      media: { mimeType: 'image/png', dataBase64: png },
      placement: { sheetId: sheet1, row: 5, column: 6 },
    }, makeId));

    const id1 = session.active.drawings![0]!.id;
    const id2 = session.active.drawings![1]!.id;

    session.execute(groupDrawings(session.capture(), [id1, id2], makeId));
    const gid = session.active.drawings![0]!.groupId;
    expect(gid).toBeTruthy();
    expect(session.active.drawings![1]!.groupId).toBe(gid);

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(sameAuthoredWorkbook(loaded, session.active)).toBe(true);
    expect(loaded.drawings![0]!.groupId).toBe(gid);
    expect(loaded.drawings![1]!.groupId).toBe(gid);

    session.execute(updateDrawingsPlacement(session.capture(), [
      { id: id1, patch: { column: 1, offsetX: 0 } },
      { id: id2, patch: { column: 1, offsetX: 0 } },
    ], 'Align Pictures'));
    expect(session.active.drawings![0]!.placement.column).toBe(1);
    expect(session.active.drawings![1]!.placement.column).toBe(1);

    session.execute(ungroupDrawings(session.capture(), [gid!]));
    expect(session.active.drawings![0]!.groupId).toBeUndefined();
    expect(session.active.drawings![1]!.groupId).toBeUndefined();

    session.execute(deleteDrawings(session.capture(), [id1, id2]));
    expect(session.active.drawings).toBeUndefined();
    expect(session.active.media).toBeUndefined();
  });

  it('supports insertShape, insertConnector, style/text/preset conversion, endpoint updates, undo/redo, axis shifts, and .exlt persistence', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheet1 = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId: sheet1, row: 2, column: 2, width: 150, height: 90 },
    }, makeId));
    const shape1 = session.active.drawings![0]! as ShapeObject;
    expect(shape1.kind).toBe('shape');
    expect(shape1.name).toBe('Shape 1');
    expect(shape1.fill?.colorRgb).toBe('4472C4');

    session.execute(updateShapeText(session.capture(), shape1.id, 'Quarterly Summary', {
      bold: true,
      fontSize: 13,
      align: 'center',
      verticalAlign: 'middle',
    }));
    session.execute(updateShapeStyle(session.capture(), shape1.id, {
      fill: { kind: 'solid', colorRgb: '2E75B6' },
      outline: { colorRgb: '1F4E79', width: 2, dash: 'dash' },
      opacity: 0.9,
    }));
    session.execute(convertShapePreset(session.capture(), shape1.id, 'roundRect'));
    const updatedShape = session.active.drawings![0]! as ShapeObject;
    expect(updatedShape.preset).toBe('roundRect');
    expect(updatedShape.text).toBe('Quarterly Summary');
    expect(updatedShape.textStyle?.bold).toBe(true);
    expect(updatedShape.fill?.colorRgb).toBe('2E75B6');
    expect(updatedShape.outline?.dash).toBe('dash');
    expect(updatedShape.opacity).toBe(0.9);

    // Text Box + Elbow Arrow connector
    session.execute(insertShape(session.capture(), {
      preset: 'textBox',
      placement: { sheetId: sheet1, row: 4, column: 3 },
      text: 'Callout note',
    }, makeId));
    session.execute(insertConnector(session.capture(), {
      routing: 'elbow',
      placement: { sheetId: sheet1, row: 3, column: 5, width: 120, height: 60 },
      startPoint: { x: 0, y: 0 },
      endPoint: { x: 1, y: 1 },
      endArrow: 'triangle',
    }, makeId));

    const textBox = session.active.drawings![1]! as ShapeObject;
    const conn = session.active.drawings![2]! as ConnectorObject;
    expect(textBox.name).toBe('TextBox 1');
    expect(textBox.textStyle?.align).toBe('left');
    expect(conn.kind).toBe('connector');
    expect(conn.name).toBe('Elbow Connector 1');
    expect(conn.endArrow).toBe('triangle');

    session.execute(updateConnector(session.capture(), conn.id, {
      startPoint: { x: 0, y: 1 },
      endPoint: { x: 1, y: 0 },
      startArrow: 'oval',
      placement: { width: 180, height: 80 },
    }));
    const updatedConn = session.active.drawings![2]! as ConnectorObject;
    expect(updatedConn.startPoint).toEqual({ x: 0, y: 1 });
    expect(updatedConn.startArrow).toBe('oval');
    expect(updatedConn.placement.width).toBe(180);

    // Axis row insert shifts shape/connector anchors
    session.execute(editAxis(session.capture(), sheet1, { axis: 'row', start: 1, count: 2, delete: false }));
    expect(session.active.drawings![0]!.placement.row).toBe(4);
    expect(session.active.drawings![2]!.placement.row).toBe(5);

    // Round-trip losslessly in .exlt v1
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(sameAuthoredWorkbook(loaded, session.active)).toBe(true);
    expect(loaded.drawings).toHaveLength(3);
    expect((loaded.drawings![0]! as ShapeObject).preset).toBe('roundRect');
    expect((loaded.drawings![1]! as ShapeObject).text).toBe('Callout note');
    expect((loaded.drawings![2]! as ConnectorObject).startArrow).toBe('oval');

    // Undo / Redo works atomically
    expect(session.undo()).toBe(true);
    expect(session.active.drawings![0]!.placement.row).toBe(2);
    expect(session.redo()).toBe(true);
    expect(session.active.drawings![0]!.placement.row).toBe(4);

    // Duplicate & delete shape
    session.execute(duplicateDrawing(session.capture(), shape1.id, makeId));
    expect(session.active.drawings).toHaveLength(4);
    expect(session.active.drawings![3]!.name).toBe('Shape 2');
    session.execute(deleteDrawing(session.capture(), session.active.drawings![3]!.id));
    expect(session.active.drawings).toHaveLength(3);
  });

  it('reorders overlapping floating pictures and shapes cleanly past hidden/in-cell drawings and persists adjustments/alignment', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    const pngBase64 = encodeBase64Bytes(makeTestPngBytes(80, 60));

    // Insert floating picture, in-cell picture, hidden shape, and two visible floating shapes
    session.execute(insertPicture(session.capture(), {
      placement: { sheetId, row: 2, column: 2, width: 120, height: 80 },
      media: { mimeType: 'image/png', dataBase64: pngBase64, width: 80, height: 60 },
    }, makeId));
    const picId = session.active.drawings![0]!.id;

    session.execute(insertPicture(session.capture(), {
      placement: { sheetId, row: 1, column: 1 },
      media: { mimeType: 'image/png', dataBase64: pngBase64, width: 80, height: 60 },
      inCell: true,
    }, makeId));

    session.execute(insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId, row: 3, column: 3, width: 90, height: 50 },
    }, makeId));
    const hiddenShapeId = session.active.drawings![2]!.id;
    session.execute(updateShapeStyle(session.capture(), hiddenShapeId, { hidden: true }));

    session.execute(insertShape(session.capture(), {
      preset: 'rightArrow',
      placement: { sheetId, row: 2, column: 2, width: 140, height: 80 },
      adjustments: { adj1: 0.3, adj2: 0.2 },
    }, makeId));
    const arrowId = session.active.drawings![3]!.id;

    const getZ = (id: string) => session.active.drawings!.find(d => d.id === id)!.placement.zIndex ?? 0;
    expect(getZ(arrowId)).toBeGreaterThan(getZ(picId));

    // Send arrow backward once: must swap directly behind picId without wasting steps on inCell/hidden items
    session.execute(reorderDrawing(session.capture(), arrowId, 'sendBackward'));
    expect(getZ(arrowId)).toBeLessThan(getZ(picId));

    // Bring arrow forward once: swaps directly back in front of picId
    session.execute(reorderDrawing(session.capture(), arrowId, 'bringForward'));
    expect(getZ(arrowId)).toBeGreaterThan(getZ(picId));

    // Send picture to front and back cleanly
    session.execute(reorderDrawing(session.capture(), picId, 'bringToFront'));
    expect(getZ(picId)).toBeGreaterThan(getZ(arrowId));
    session.execute(reorderDrawing(session.capture(), picId, 'sendToBack'));
    expect(getZ(picId)).toBeLessThan(getZ(arrowId));

    // Multi-shape text alignment + adjustments round-trip
    session.execute(updateShapesTextStyle(session.capture(), [arrowId, hiddenShapeId], {
      align: 'right',
      verticalAlign: 'bottom',
    }));
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    const loadedArrow = loaded.drawings!.find(d => d.id === arrowId) as ShapeObject;
    expect(loadedArrow.adjustments).toEqual({ adj1: 0.3, adj2: 0.2 });
    expect(loadedArrow.textStyle?.align).toBe('right');
    expect(loadedArrow.textStyle?.verticalAlign).toBe('bottom');
  });

  it('skips non-overlapping intermediate drawings so single-step Bring Forward and Send Backward always cross the overlapping object', () => {
    const { doc, makeId } = buildWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    const pngBase64 = encodeBase64Bytes(makeTestPngBytes(80, 60));

    // Bottom: floating Picture at B2 (z=1)
    session.execute(insertPicture(session.capture(), {
      placement: { sheetId, row: 2, column: 2, width: 120, height: 80 },
      media: { mimeType: 'image/png', dataBase64: pngBase64, width: 80, height: 60 },
    }, makeId));
    const picId = session.active.drawings![0]!.id;

    // Middle non-overlapping shapes at H10 and H15 (z=2, z=3)
    session.execute(insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId, row: 10, column: 8, width: 90, height: 50 },
    }, makeId));
    session.execute(insertShape(session.capture(), {
      preset: 'ellipse',
      placement: { sheetId, row: 15, column: 8, width: 90, height: 50 },
    }, makeId));

    // Top overlapping Shape at B2 (z=4)
    session.execute(insertShape(session.capture(), {
      preset: 'rightArrow',
      placement: { sheetId, row: 2, column: 2, width: 140, height: 80 },
    }, makeId));
    const topArrowId = session.active.drawings![3]!.id;

    const getZ = (id: string) => session.active.drawings!.find(d => d.id === id)!.placement.zIndex ?? 0;
    expect(getZ(topArrowId)).toBeGreaterThan(getZ(picId));

    // A single Bring Forward on picId jumps past the two non-overlapping shapes and above topArrowId
    session.execute(reorderDrawing(session.capture(), picId, 'bringForward'));
    expect(getZ(picId)).toBeGreaterThan(getZ(topArrowId));

    // A single Send Backward on picId moves it directly below topArrowId
    session.execute(reorderDrawing(session.capture(), picId, 'sendBackward'));
    expect(getZ(picId)).toBeLessThan(getZ(topArrowId));
  });

  it('supports updateShapesStyle (effects + WordArt text), updateDrawingMeta, setAllDrawingsHidden, and convertShapePreset with .exlt persistence', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    const pngBase64 = encodeBase64Bytes(makeTestPngBytes(64, 48));

    session.execute(insertPicture(session.capture(), {
      placement: { sheetId, row: 2, column: 2, width: 100, height: 60 },
      media: { mimeType: 'image/png', dataBase64: pngBase64, width: 64, height: 48 },
    }, makeId));
    const picId = session.active.drawings![0]!.id;

    session.execute(insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId, row: 3, column: 4, width: 140, height: 80 },
      text: 'Hero',
    }, makeId));
    const shapeId = session.active.drawings![1]!.id;

    session.execute(insertConnector(session.capture(), {
      routing: 'straight',
      placement: { sheetId, row: 5, column: 2, width: 120, height: 40 },
      startPoint: { x: 0, y: 0 },
      endPoint: { x: 1, y: 1 },
    }, makeId));
    const connId = session.active.drawings![2]!.id;

    // Bulk style shape + connector (effects & WordArt text outline/glow apply to shape; outline applies to both)
    session.execute(updateShapesStyle(session.capture(), [shapeId, connId], {
      fill: { kind: 'solid', colorRgb: 'ED7D31' },
      outline: { colorRgb: 'AE5A21', width: 2.25, dash: 'dash' },
      effects: { shadow: 'outerBottomRight', glow: { colorRgb: 'FFC000', size: 8 } },
      textStyle: { colorRgb: 'FFFFFF', outlineColorRgb: '4472C4', shadow: 'glow', glowColorRgb: '4472C4', bold: true },
    }));

    session.execute(convertShapePreset(session.capture(), shapeId, 'star5'));

    // Metadata updates across Picture, Shape, Connector (rename, altText, hidden)
    session.execute(updateDrawingMeta(session.capture(), picId, { name: 'Product Photo', altText: 'Front shot', decorative: false }));
    session.execute(updateDrawingMeta(session.capture(), shapeId, { name: 'Callout Star', hidden: true }));
    session.execute(updateDrawingMeta(session.capture(), connId, { altText: 'Flow arrow', decorative: true }));

    expect(session.active.drawings!.find(d => d.id === shapeId)?.hidden).toBe(true);

    // Show All / Hide All
    session.execute(setAllDrawingsHidden(session.capture(), sheetId, false));
    expect(session.active.drawings!.every(d => d.hidden !== true)).toBe(true);
    session.execute(setAllDrawingsHidden(session.capture(), sheetId, true));
    expect(session.active.drawings!.every(d => d.hidden === true)).toBe(true);
    session.execute(setAllDrawingsHidden(session.capture(), sheetId, false));

    // Lossless .exlt v1 round-trip
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(sameAuthoredWorkbook(loaded, session.active)).toBe(true);
    const loadedShape = loaded.drawings!.find(d => d.id === shapeId) as ShapeObject;
    const loadedConn = loaded.drawings!.find(d => d.id === connId) as ConnectorObject;
    expect(loadedShape.name).toBe('Callout Star');
    expect(loadedShape.preset).toBe('star5');
    expect(loadedShape.effects?.shadow).toBe('outerBottomRight');
    expect(loadedShape.effects?.glow).toEqual({ colorRgb: 'FFC000', size: 8 });
    expect(loadedShape.textStyle?.outlineColorRgb).toBe('4472C4');
    expect(loadedShape.textStyle?.shadow).toBe('glow');
    expect(loadedConn.outline?.dash).toBe('dash');
    expect(loadedConn.decorative).toBe(true);
  });

  it('coalesces grouped objects onto contiguous z-levels and moves them together in front of or behind an overlapping picture', () => {
    const { doc, makeId } = buildWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    const pngBase64 = encodeBase64Bytes(makeTestPngBytes(80, 60));

    // Shape A (z=1), Picture (z=2), Shape B (z=3) all overlapping at B2
    session.execute(insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId, row: 2, column: 2, width: 120, height: 80 },
    }, makeId));
    const shapeA = session.active.drawings![0]!.id;

    session.execute(insertPicture(session.capture(), {
      placement: { sheetId, row: 2, column: 2, width: 120, height: 80 },
      media: { mimeType: 'image/png', dataBase64: pngBase64, width: 80, height: 60 },
    }, makeId));
    const picId = session.active.drawings![1]!.id;

    session.execute(insertShape(session.capture(), {
      preset: 'plus',
      placement: { sheetId, row: 2, column: 2, width: 120, height: 80 },
    }, makeId));
    const shapeB = session.active.drawings![2]!.id;

    const getZ = (id: string) => session.active.drawings!.find(d => d.id === id)!.placement.zIndex ?? 0;
    expect(getZ(shapeA)).toBeLessThan(getZ(picId));
    expect(getZ(shapeB)).toBeGreaterThan(getZ(picId));

    // Grouping Shape A + Shape B brings both onto contiguous z-levels together on the same side of Picture
    session.execute(groupDrawings(session.capture(), [shapeA, shapeB], makeId));
    expect(getZ(shapeA)).toBeGreaterThan(getZ(picId));
    expect(getZ(shapeB)).toBeGreaterThan(getZ(picId));

    // Single Send Backward on the group moves BOTH shapes behind Picture together
    session.execute(reorderDrawing(session.capture(), shapeB, 'sendBackward'));
    expect(getZ(shapeA)).toBeLessThan(getZ(picId));
    expect(getZ(shapeB)).toBeLessThan(getZ(picId));

    // Single Bring Forward on the group brings BOTH shapes in front of Picture together
    session.execute(reorderDrawing(session.capture(), shapeA, 'bringForward'));
    expect(getZ(shapeA)).toBeGreaterThan(getZ(picId));
    expect(getZ(shapeB)).toBeGreaterThan(getZ(picId));
  });

  it('clears individual shape effects without dropping sibling effects, clears all effects via null, and persists rich textStyle effects', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId, row: 2, column: 2, width: 140, height: 90 },
      text: 'Styled Text',
    }, makeId));
    const shapeId = session.active.drawings![0]!.id;

    // Apply both shadow and glow, then clear only shadow via undefined key
    session.execute(updateShapeStyle(session.capture(), shapeId, {
      effects: { shadow: 'outer-br', glow: { colorRgb: '4EA1FF', size: 8 } },
    }));
    session.execute(updateShapeStyle(session.capture(), shapeId, {
      effects: { shadow: undefined },
    }));
    let shape = session.active.drawings![0] as ShapeObject;
    expect(shape.effects?.shadow).toBeUndefined();
    expect(shape.effects?.glow).toEqual({ colorRgb: '4EA1FF', size: 8 });

    // Clear all shape effects via null
    session.execute(updateShapeStyle(session.capture(), shapeId, { effects: null }));
    shape = session.active.drawings![0] as ShapeObject;
    expect(shape.effects).toBeUndefined();

    // Rich WordArt textStyle fields round-trip in .exlt v1
    session.execute(updateShapesTextStyle(session.capture(), [shapeId], {
      fontFamily: 'Arial',
      fontSize: 18,
      bold: true,
      italic: true,
      underline: true,
      shadowPreset: 'outer-br',
      reflection: 'tight-touch',
      glow: { colorRgb: 'ED7D31', size: 8 },
      bevel: 'circle',
      rotation3d: 'persp-front',
      transform: 'arch-up',
    }));

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(sameAuthoredWorkbook(loaded, session.active)).toBe(true);
    const loadedShape = loaded.drawings!.find(d => d.id === shapeId) as ShapeObject;
    expect(loadedShape.textStyle).toMatchObject({
      fontFamily: 'Arial',
      fontSize: 18,
      bold: true,
      italic: true,
      underline: true,
      shadowPreset: 'outer-br',
      reflection: 'tight-touch',
      glow: { colorRgb: 'ED7D31', size: 8 },
      bevel: 'circle',
      rotation3d: 'persp-front',
      transform: 'arch-up',
    });
  });

  it('extracts editable vertices from presets, moves vertices for Edit Points, applies partial-range textRuns, and persists both in .exlt v1', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(insertShape(session.capture(), {
      preset: 'rightArrow',
      placement: { sheetId, row: 2, column: 2, width: 160, height: 90 },
      text: 'Hello World',
    }, makeId));
    const shapeId = session.active.drawings![0]!.id;

    // Extract vertices & drag tip point
    const extracted = extractCustomPathsFromPreset('rightArrow');
    expect(extracted.length).toBeGreaterThan(0);
    expect(extracted[0]!.points.length).toBe(7);
    const movedPaths = moveCustomPathVertex(extracted, 0, 3, 1.15, 0.45);
    expect(movedPaths[0]!.points[3]!.x).toBe(1.15);
    session.execute(updateShapeStyle(session.capture(), shapeId, { customPaths: movedPaths }));
    const builtSvg = buildSvgPathsFromCustomPaths((session.active.drawings![0] as ShapeObject).customPaths!, 160, 90);
    expect(builtSvg[0]!.d).toContain('184 ');

    // Partial-text run formatting: bold only "World" (6..11)
    const runs = applyStyleToTextRange('Hello World', undefined, 6, 11, { bold: true, colorRgb: 'ED7D31' });
    expect(runs).toEqual([
      { text: 'Hello ' },
      { text: 'World', style: { bold: true, colorRgb: 'ED7D31' } },
    ]);
    const preserved = updateTextPreservingRuns('Hello World', runs, 'Hello Big World');
    expect(preserved).toEqual([
      { text: 'Hello Big ' },
      { text: 'World', style: { bold: true, colorRgb: 'ED7D31' } },
    ]);
    const preservedInsideBold = updateTextPreservingRuns('Hello World', runs, 'Hello Woorld');
    expect(preservedInsideBold).toEqual([
      { text: 'Hello ' },
      { text: 'Woorld', style: { bold: true, colorRgb: 'ED7D31' } },
    ]);
    session.execute(updateShapeStyle(session.capture(), shapeId, { text: 'Hello World', textRuns: runs }));

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(sameAuthoredWorkbook(loaded, session.active)).toBe(true);
    const reloaded = loaded.drawings!.find(d => d.id === shapeId) as ShapeObject;
    expect(reloaded.customPaths?.[0]?.points[3]?.x).toBe(1.15);
    expect(reloaded.textRuns).toEqual(runs);
  });

  it('persists shape gradient, texture, picture fills (preserving referenced media) and outline sketch in .exlt v1', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId, row: 2, column: 2, width: 140, height: 80 },
    }, makeId));
    session.execute(insertShape(session.capture(), {
      preset: 'ellipse',
      placement: { sheetId, row: 2, column: 5, width: 120, height: 80 },
    }, makeId));
    const rectId = session.active.drawings![0]!.id;
    const ovalId = session.active.drawings![1]!.id;

    // Gradient + Sketched on rect
    session.execute(updateShapeStyle(session.capture(), rectId, {
      fill: { kind: 'gradient', colorRgb: '4472C4', gradientVariant: 'light-down' },
      outline: { colorRgb: '2F5597', width: 1.5, dash: 'solid', sketch: 'curved' },
    }));
    // Texture on oval, then replaced with Picture fill
    session.execute(updateShapeStyle(session.capture(), ovalId, {
      fill: { kind: 'texture', textureId: 'oak' },
    }));
    expect((session.active.drawings![1] as ShapeObject).fill).toEqual({ kind: 'texture', textureId: 'oak' });

    const pngBytes = makeTestPngBytes(1, 1);
    session.execute(setShapePictureFill(session.capture(), [ovalId], {
      mimeType: 'image/png',
      dataBase64: encodeBase64Bytes(pngBytes),
      width: 1,
      height: 1,
      fileName: 'fill.png',
    }, makeId));
    const ovalAfterPic = session.active.drawings!.find(d => d.id === ovalId) as ShapeObject;
    expect(ovalAfterPic.fill?.kind).toBe('picture');
    expect(ovalAfterPic.fill?.mediaId).toBeTruthy();
    expect(session.active.media?.some(m => m.id === ovalAfterPic.fill?.mediaId)).toBe(true);

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(sameAuthoredWorkbook(loaded, session.active)).toBe(true);
    const reloadedRect = loaded.drawings!.find(d => d.id === rectId) as ShapeObject;
    const reloadedOval = loaded.drawings!.find(d => d.id === ovalId) as ShapeObject;
    expect(reloadedRect.fill?.gradientVariant).toBe('light-down');
    expect(reloadedRect.outline?.sketch).toBe('curved');
    expect(reloadedOval.fill?.mediaId).toBe(ovalAfterPic.fill?.mediaId);
    expect(loaded.media?.some(m => m.id === reloadedOval.fill?.mediaId)).toBe(true);
  });

  it('sets, edits, removes, undoes/redoes, and persists shape hyperlinks in .exlt v1', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId, row: 1, column: 1, width: 120, height: 70 },
    }, makeId));
    const shapeId = session.active.drawings![0]!.id;

    session.execute(updateDrawingMeta(session.capture(), shapeId, {
      hyperlink: { location: 'Sheet1!D8', tooltip: 'Jump to D8' },
    }));
    expect((session.active.drawings![0] as ShapeObject).hyperlink).toEqual({
      location: 'Sheet1!D8',
      tooltip: 'Jump to D8',
    });

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(sameAuthoredWorkbook(loaded, session.active)).toBe(true);
    expect((loaded.drawings![0] as ShapeObject).hyperlink).toEqual({
      location: 'Sheet1!D8',
      tooltip: 'Jump to D8',
    });

    session.execute(updateDrawingMeta(session.capture(), shapeId, { hyperlink: null }));
    expect((session.active.drawings![0] as ShapeObject).hyperlink).toBeUndefined();
    session.undo();
    expect((session.active.drawings![0] as ShapeObject).hyperlink).toEqual({
      location: 'Sheet1!D8',
      tooltip: 'Jump to D8',
    });
  });

  it('applies, persists, and clears effects on connectors via updateConnector and updateShapesStyle', async () => {
    const { doc, makeId } = buildWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(insertConnector(session.capture(), {
      routing: 'straight',
      placement: { sheetId, row: 1, column: 1, width: 140, height: 60 },
      endArrow: 'triangle',
    }, makeId));
    const connId = session.active.drawings![0]!.id;

    session.execute(updateShapesStyle(session.capture(), [connId], {
      effects: { shadow: 'outer-br', glow: { colorRgb: 'FFC000', size: 8 } },
    }));
    const withEffects = session.active.drawings![0] as ConnectorObject;
    expect(withEffects.effects).toEqual({ shadow: 'outer-br', glow: { colorRgb: 'FFC000', size: 8 } });

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(sameAuthoredWorkbook(loaded, session.active)).toBe(true);
    expect((loaded.drawings![0] as ConnectorObject).effects).toEqual({
      shadow: 'outer-br',
      glow: { colorRgb: 'FFC000', size: 8 },
    });

    session.execute(updateConnector(session.capture(), connId, { effects: null }));
    expect((session.active.drawings![0] as ConnectorObject).effects).toBeUndefined();
  });

  it('steps font sizes per size group independently for mixed-size shapes and partial text ranges', () => {
    const { doc, makeId } = buildWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId, row: 1, column: 1, width: 160, height: 80 },
      text: 'Small Large',
    }, makeId));
    const shapeId = session.active.drawings![0]!.id;
    // Set "Large" (6..11) to 20pt while "Small " inherits 11pt base
    const runs = applyStyleToTextRange('Small Large', undefined, 6, 11, { fontSize: 20 });
    session.execute(updateShapeStyle(session.capture(), shapeId, { text: 'Small Large', textRuns: runs }));

    // Whole-shape Increase Font Size -> 11pt -> 12pt and 20pt -> 22pt
    session.execute(stepShapesFontSize(session.capture(), [shapeId], 1));
    let shape = session.active.drawings![0] as ShapeObject;
    expect(shape.textStyle?.fontSize).toBe(12);
    expect(shape.textRuns).toEqual([
      { text: 'Small ' },
      { text: 'Large', style: { fontSize: 22 } },
    ]);

    // Partial selection covering "ll La" (3..8) steps 12->14 and 22->24 independently
    const partial = stepFontSizeInTextRange('Small Large', shape.textRuns, shape.textStyle?.fontSize ?? 11, 3, 8, 1);
    expect(partial).toEqual([
      { text: 'Sma' },
      { text: 'll ', style: { fontSize: 14 } },
      { text: 'La', style: { fontSize: 24 } },
      { text: 'rge', style: { fontSize: 22 } },
    ]);
  });

  it('persists defaultShapeStyle with Undo/Redo in .exlt v1 and OOXML xl/theme/theme1.xml', async () => {
    const { doc, makeId } = buildWorkbook();
    const session = new WorkbookSession(doc, { makeId });
    const style = {
      fill: { kind: 'solid' as const, colorRgb: 'ED7D31' },
      outline: { colorRgb: 'AE5A21', width: 2, dash: 'dash' as const },
      textColorRgb: 'FFFFFF',
      textStyle: { colorRgb: 'FFFFFF', fontSize: 14, bold: true },
      opacity: 0.85,
    };

    session.execute(setDefaultShapeStyle(session.capture(), style));
    expect(session.active.defaultShapeStyle).toEqual(style);

    session.undo();
    expect(session.active.defaultShapeStyle).toBeUndefined();
    session.redo();
    expect(session.active.defaultShapeStyle).toEqual(style);

    // Native .exlt round-trip
    const exltBlob = await saveNativePackage(session.active);
    const exltLoaded = await loadNativePackage(exltBlob);
    expect(exltLoaded.defaultShapeStyle).toEqual(style);

    // OOXML .xlsx round-trip via xl/theme/theme1.xml <a:objectDefaults><a:spDef>
    const { blob: xlsxBlob } = await writeXlsx(session.active);
    const { document: xlsxLoaded, report } = await importXlsx(xlsxBlob, { makeId });
    expect(report.has('drawings')).toBe(false);
    expect(xlsxLoaded.defaultShapeStyle).toEqual(style);
  });
});
