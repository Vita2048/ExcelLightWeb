import { describe, expect, it } from 'vitest';
import {
  encodeBase64Bytes,
  inspectMediaBytes,
  type PictureObject,
} from '../../src/core/drawing';
import { newWorkbook } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';
import { WorkbookSession } from '../../src/application/workbook-session';
import { resetPicture, updatePictureStyle } from '../../src/application/drawing-commands';
import { buildPictureVisualStyles } from '../../src/features/drawings/picture-effects';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { importDrawings } from '../../src/persistence/xlsx/xlsx-drawings';
import { parseXmlPart } from '../../src/persistence/xlsx/xlsx-xml';
import {
  decodeJxrToPngBytes,
  encodeRgbaToPng,
  isJxrExtension,
  normalizeDecodedRgbaAlpha,
} from '../../src/persistence/media/jxr-decoder';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('JPEG XR (.wdp) WASM decoder and Reset Picture originalMediaId', () => {
  it('recognizes .wdp, .jxr, and .hdp extensions', () => {
    expect(isJxrExtension('wdp')).toBe(true);
    expect(isJxrExtension('.WDP')).toBe(true);
    expect(isJxrExtension('jxr')).toBe(true);
    expect(isJxrExtension('hdp')).toBe(true);
    expect(isJxrExtension('png')).toBe(false);
  });

  it('loads the real jxr-decoder.wasm module and rejects empty or corrupt payloads cleanly', async () => {
    expect(await decodeJxrToPngBytes(new Uint8Array(0))).toBeUndefined();
    const corrupt = new Uint8Array([0x49, 0x49, 0xbc, 0x01, 0xde, 0xad, 0xbe, 0xef]);
    expect(await decodeJxrToPngBytes(corrupt)).toBeUndefined();
  });

  it('normalizes all-zero alpha from jxrlib RGB-to-RGBA conversion to opaque while preserving real alpha', () => {
    const opaqueRgbZeroAlpha = new Uint8ClampedArray([30, 29, 27, 0, 120, 80, 40, 0]);
    normalizeDecodedRgbaAlpha(opaqueRgbZeroAlpha);
    expect(Array.from(opaqueRgbZeroAlpha)).toEqual([30, 29, 27, 255, 120, 80, 40, 255]);

    const realAlpha = new Uint8ClampedArray([30, 29, 27, 0, 10, 20, 30, 128]);
    normalizeDecodedRgbaAlpha(realAlpha);
    expect(Array.from(realAlpha)).toEqual([30, 29, 27, 0, 10, 20, 30, 128]);
  });

  it('encodes RGBA pixels into valid zlib-wrapped PNG bytes accepted by inspectMediaBytes', async () => {
    const rgba = new Uint8ClampedArray([
      255, 0, 0, 255, 0, 255, 0, 255,
      0, 0, 255, 255, 255, 255, 0, 255,
    ]);
    const png = await encodeRgbaToPng(2, 2, rgba);
    expect(Array.from(png.subarray(0, 8))).toEqual([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    // Verify zlib header byte inside IDAT chunk (chunk length=4, 'IDAT'=4, data[0]=0x78)
    const idatOffset = 8 + 12 + 13;
    expect(String.fromCharCode(...png.subarray(idatOffset + 4, idatOffset + 8))).toBe('IDAT');
    expect(png[idatOffset + 8]).toBe(0x78);

    const inspected = inspectMediaBytes('image/png', png);
    expect(inspected.width).toBe(2);
    expect(inspected.height).toBe(2);
  });

  it('round-trips PictureObject.originalMediaId in .exlt v1 and restores it on Reset Picture with Undo/Redo', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;

    const bakedPng = await encodeRgbaToPng(2, 2, new Uint8ClampedArray(16).fill(128));
    const originalPng = await encodeRgbaToPng(4, 3, new Uint8ClampedArray(48).fill(255));
    const bakedMediaId = makeId();
    const originalMediaId = makeId();
    const picId = makeId();

    const doc = {
      ...base,
      media: [
        {
          id: bakedMediaId,
          mimeType: 'image/png' as const,
          dataBase64: encodeBase64Bytes(bakedPng),
          width: 2,
          height: 2,
          fileName: 'image2.png',
        },
        {
          id: originalMediaId,
          mimeType: 'image/png' as const,
          dataBase64: encodeBase64Bytes(originalPng),
          width: 4,
          height: 3,
          fileName: 'hdphoto1.png',
        },
      ],
      drawings: [
        {
          kind: 'picture' as const,
          id: picId,
          name: 'Picture 1',
          mediaId: bakedMediaId,
          originalMediaId,
          placement: { sheetId, row: 1, column: 1, offsetX: 0, offsetY: 0, width: 100, height: 80 },
        },
      ],
    };

    validateWorkbook(doc);

    // .exlt v1 round-trip
    const blob = await saveNativePackage(doc);
    const loaded = await loadNativePackage(blob);
    const loadedPic = loaded.drawings?.[0] as PictureObject;
    expect(loadedPic.mediaId).toBe(bakedMediaId);
    expect(loadedPic.originalMediaId).toBe(originalMediaId);
    expect(loaded.media).toHaveLength(2);

    // Reset Picture restores originalMediaId, drops bakedMediaId, and supports Undo/Redo
    const session = new WorkbookSession(loaded, { makeId });
    session.execute(resetPicture(session.capture(), picId, true));
    const afterReset = session.active.drawings?.[0] as PictureObject;
    expect(afterReset.mediaId).toBe(originalMediaId);
    expect(afterReset.originalMediaId).toBeUndefined();
    expect(session.active.media).toHaveLength(1);
    expect(session.active.media?.[0]?.id).toBe(originalMediaId);

    session.undo();
    const afterUndo = session.active.drawings?.[0] as PictureObject;
    expect(afterUndo.mediaId).toBe(bakedMediaId);
    expect(afterUndo.originalMediaId).toBe(originalMediaId);
    expect(session.active.media).toHaveLength(2);

    session.redo();
    const afterRedo = session.active.drawings?.[0] as PictureObject;
    expect(afterRedo.mediaId).toBe(originalMediaId);
    expect(afterRedo.originalMediaId).toBeUndefined();
  });

  it('imports <a14:imgEffect><a14:artisticCement/></a14:imgEffect>, skips double-filtering baked PNG, and restores originalMediaId on change/None', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;

    const bakedPng = await encodeRgbaToPng(2, 2, new Uint8ClampedArray(16).fill(128));
    const originalPng = await encodeRgbaToPng(2, 2, new Uint8ClampedArray(16).fill(255));

    const sheetXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetData/><drawing r:id="rId1"/></worksheet>';
    const sheetRelsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' +
      '</Relationships>';
    const drawingXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
      '<xdr:oneCellAnchor>' +
      '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:ext cx="952500" cy="952500"/>' +
      '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Cement Pic"/><xdr:cNvPicPr/></xdr:nvPicPr>' +
      '<xdr:blipFill><a:blip r:embed="rId1"><a:extLst>' +
      '<a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps>' +
      '<a14:imgLayer r:embed="rId2"><a14:imgEffect><a14:artisticCement/></a14:imgEffect></a14:imgLayer>' +
      '</a14:imgProps></a:ext></a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>';
    const drawingRelsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>' +
      '<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2007/relationships/hdphoto" Target="../media/hdphoto1.wdp"/>' +
      '</Relationships>';

    const enc = new TextEncoder();
    const parts = new Map<string, Uint8Array>([
      ['xl/drawings/drawing1.xml', enc.encode(drawingXml)],
      ['xl/drawings/_rels/drawing1.xml.rels', enc.encode(drawingRelsXml)],
      ['xl/media/image1.png', bakedPng],
      ['xl/media/hdphoto1.wdp', new Uint8Array([1, 2, 3])],
    ]);
    const decodedWdpMedia = new Map<string, Uint8Array>([['xl/media/hdphoto1.wdp', originalPng]]);

    const imported = importDrawings(
      base,
      [{
        id: sheetId,
        name: base.sheets[0]!.name,
        targetPath: 'xl/worksheets/sheet1.xml',
        root: parseXmlPart(enc.encode(sheetXml), 'sheet1').root,
        rels: [{
          id: 'rId1',
          type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing',
          target: 'xl/drawings/drawing1.xml',
        }],
      }],
      parts,
      [],
      makeId,
      decodedWdpMedia,
    );
    expect(imported.importedMediaParts.has('xl/media/hdphoto1.wdp')).toBe(true);
    const pic = imported.document.drawings?.[0] as PictureObject;
    expect(pic.adjustments?.artisticEffect).toBe('cement');
    expect(pic.originalMediaId).toBeDefined();
    expect(pic.mediaId).not.toBe(pic.originalMediaId);

    // While originalMediaId is attached, CSS artistic filter is skipped so Excel's baked PNG isn't double-filtered
    expect(buildPictureVisualStyles(pic).imgFilter).toBe('');

    const bakedId = pic.mediaId;
    const origId = pic.originalMediaId!;
    const session = new WorkbookSession(imported.document, { makeId });

    // Selecting 'none' restores originalMediaId, removes baked PNG, and clears artisticEffect
    session.execute(updatePictureStyle(session.capture(), pic.id, { adjustments: { artisticEffect: 'none' } }));
    const cleared = session.active.drawings?.[0] as PictureObject;
    expect(cleared.mediaId).toBe(origId);
    expect(cleared.originalMediaId).toBeUndefined();
    expect(cleared.adjustments?.artisticEffect).toBe('none');
    expect(session.active.media).toHaveLength(1);

    // Undo restores baked PNG + originalMediaId + cement
    session.undo();
    const undone = session.active.drawings?.[0] as PictureObject;
    expect(undone.mediaId).toBe(bakedId);
    expect(undone.originalMediaId).toBe(origId);
    expect(undone.adjustments?.artisticEffect).toBe('cement');

    // Switching to 'blur' swaps to originalMediaId and now applies CSS blur filter
    session.execute(updatePictureStyle(session.capture(), pic.id, { adjustments: { artisticEffect: 'blur' } }));
    const blurred = session.active.drawings?.[0] as PictureObject;
    expect(blurred.mediaId).toBe(origId);
    expect(blurred.originalMediaId).toBeUndefined();
    expect(buildPictureVisualStyles(blurred).imgFilter).toBe('blur(3px)');
  });
});
