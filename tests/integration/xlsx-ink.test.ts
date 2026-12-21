import { describe, expect, it } from 'vitest';
import type { InkStroke } from '../../src/core/ink';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { readProbeParts, writeProbeParts } from '../../src/persistence/bounded-zip';
import { writeXlsx } from '../../src/persistence/xlsx/xlsx-export';
import { importXlsx } from '../../src/persistence/xlsx/xlsx-import';
import { decodeInkMlTrace, inkContentType } from '../../src/persistence/xlsx/xlsx-ink';
import { exchangeCodes } from '../../src/persistence/xlsx/xlsx-report';

let nextId = 1;
const makeId = () => `id-${nextId++}`;
const encode = (xml: string): Uint8Array<ArrayBuffer> => Uint8Array.from(new TextEncoder().encode(xml));
const decode = (bytes: Uint8Array | undefined): string => bytes ? new TextDecoder().decode(bytes) : '';

// Minimal valid 1x1 PNG bytes for <mc:Fallback> reference check
const tinyPng = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
  0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
  0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4, 0x89,
  0x00, 0x00, 0x00, 0x0d, 0x49, 0x44, 0x41, 0x54,
  0x78, 0x9c, 0x63, 0x00, 0x01, 0x00, 0x00, 0x05, 0x00, 0x01,
  0x0d, 0x0a, 0x2d, 0xb4,
  0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44,
  0xae, 0x42, 0x60, 0x82,
]);

describe('OOXML InkML interchange', () => {
  it('decodes explicit, 1st-order delta, and 2nd-order delta InkML traces including compact negative transitions', () => {
    const samples = decodeInkMlTrace('3515 93,\'0\'-93,"-1"117,-2 1,-1-1', 2);
    expect(samples).toEqual([
      [3515, 93],
      [3515, 0],
      // W3C InkML uses unary prefix operators (!, ', "), not paired quotes:
      // "-1"117 -> X: 2nd-order -1 (velX = -1, X = 3514), Y: 2nd-order +117 (velY = -93 + 117 = 24, Y = 24)
      [3514, 24],
      // Sticky 2nd-order delta: velX = -3 -> 3511, velY = 24 + 1 = 25 -> 49
      [3511, 49],
      // velX = -4 -> 3507, velY = 25 - 1 = 24 -> 73
      [3507, 73],
    ]);

    const simple = decodeInkMlTrace('10 20, \'5\'-10, 5 5', 2);
    expect(simple).toEqual([
      [10, 20],
      [15, 10],
      [20, 15],
    ]);
  });

  it('imports Excel-authored InkML with <mc:Fallback> raster PNG cleanly without drawings warnings', async () => {
    const inkXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML">' +
      '<inkml:definitions>' +
      '<inkml:context xml:id="ctx0">' +
      '<inkml:inkSource xml:id="inkSrc0">' +
      '<inkml:traceFormat>' +
      '<inkml:channel name="X" type="integer" min="-2.14748E9" max="2.14748E9" units="cm"/>' +
      '<inkml:channel name="Y" type="integer" min="-2.14748E9" max="2.14748E9" units="cm"/>' +
      '</inkml:traceFormat>' +
      '<inkml:channelProperties>' +
      '<inkml:channelProperty channel="X" name="resolution" value="1000" units="1/cm"/>' +
      '<inkml:channelProperty channel="Y" name="resolution" value="1000" units="1/cm"/>' +
      '</inkml:channelProperties>' +
      '</inkml:inkSource>' +
      '</inkml:context>' +
      '<inkml:brush xml:id="br0">' +
      '<inkml:brushProperty name="width" value="0.3" units="cm"/>' +
      '<inkml:brushProperty name="height" value="0.6" units="cm"/>' +
      '<inkml:brushProperty name="color" value="#00F900"/>' +
      '<inkml:brushProperty name="tip" value="rectangle"/>' +
      '<inkml:brushProperty name="rasterOp" value="maskPen"/>' +
      '<inkml:brushProperty name="ignorePressure" value="1"/>' +
      '</inkml:brush>' +
      '</inkml:definitions>' +
      '<inkml:trace contextRef="#ctx0" brushRef="#br0">100 100,\'50\'0,50 100,-50 50</inkml:trace>' +
      '</inkml:ink>';

    const drawingXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<xdr:twoCellAnchor editAs="oneCell">' +
      '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
      'xmlns:xdr14="http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing">' +
      '<mc:Choice Requires="xdr14">' +
      '<xdr:contentPart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">' +
      '<xdr14:nvContentPartPr><xdr14:cNvPr id="5" name="Ink 4" descr="Highlight note"/><xdr14:cNvContentPartPr/></xdr14:nvContentPartPr>' +
      '<xdr14:nvPr macro=""/>' +
      '<xdr14:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></xdr14:xfrm>' +
      '</xdr:contentPart>' +
      '</mc:Choice>' +
      '<mc:Fallback><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="5" name="Ink 4"/><xdr:cNvPicPr/></xdr:nvPicPr>' +
      '<xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId2"/></xdr:blipFill>' +
      '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic></mc:Fallback>' +
      '</mc:AlternateContent>' +
      '<xdr:clientData/>' +
      '</xdr:twoCellAnchor>' +
      '</xdr:wsDr>';

    const blob = await writeProbeParts(new Map<string, Uint8Array<ArrayBuffer>>([
      ['[Content_Types].xml', encode(
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Default Extension="png" ContentType="image/png"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
        '<Override PartName="/xl/ink/ink1.xml" ContentType="application/inkml+xml"/>' +
        '</Types>',
      )],
      ['xl/_rels/workbook.xml.rels', encode(
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '</Relationships>',
      )],
      ['xl/workbook.xml', encode(
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
      )],
      ['xl/worksheets/sheet1.xml', encode(
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheetData/><drawing r:id="rId1"/></worksheet>',
      )],
      ['xl/worksheets/_rels/sheet1.xml.rels', encode(
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' +
        '</Relationships>',
      )],
      ['xl/drawings/drawing1.xml', encode(drawingXml)],
      ['xl/drawings/_rels/drawing1.xml.rels', encode(
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../ink/ink1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>' +
        '</Relationships>',
      )],
      ['xl/ink/ink1.xml', encode(inkXml)],
      ['xl/media/image1.png', tinyPng],
    ]));

    const imported = await importXlsx(blob, { makeId });
    expect(imported.report.has(exchangeCodes.drawings)).toBe(false);
    expect(imported.report.has(exchangeCodes.ink)).toBe(false);
    const strokes = imported.document.sheets[0]!.inkStrokes ?? [];
    expect(strokes).toHaveLength(1);
    expect(strokes[0]!.tool).toBe('highlighter');
    expect(strokes[0]!.colorRgb).toBe('00F900');
    expect(strokes[0]!.name).toBe('Ink 4');
    expect(strokes[0]!.altText).toBe('Highlight note');
    expect(strokes[0]!.points).toHaveLength(4);
    expect(strokes[0]!.width).toBeGreaterThan(20);
  });

  it('round-trips standard Pen and Highlighter strokes cleanly and flags approximate styling', async () => {
    const base = newWorkbook(makeId);
    const pen: InkStroke = {
      id: makeId(),
      name: 'Signature',
      tool: 'pen',
      colorRgb: 'FF3300',
      width: 3,
      opacity: 1,
      points: [
        { x: 100, y: 50 },
        { x: 150, y: 80 },
        { x: 220, y: 60 },
      ],
      zIndex: 1,
    };
    const highlighter: InkStroke = {
      id: makeId(),
      name: 'Callout',
      tool: 'highlighter',
      colorRgb: '00FF00',
      width: 18,
      opacity: 0.4,
      points: [
        { x: 120, y: 120 },
        { x: 300, y: 120 },
      ],
      zIndex: 2,
    };

    const doc: WorkbookDocument = {
      ...base,
      sheets: [{ ...base.sheets[0]!, inkStrokes: [pen, highlighter] }],
    };

    const exported = await writeXlsx(doc);
    expect(exported.report.has(exchangeCodes.ink)).toBe(false);

    const parts = await readProbeParts(exported.blob);
    expect(parts.has('xl/ink/ink1.xml')).toBe(true);
    expect(parts.has('xl/ink/ink2.xml')).toBe(true);
    expect(decode(parts.get('[Content_Types].xml'))).toContain(`ContentType="${inkContentType}"`);
    expect(decode(parts.get('xl/drawings/_rels/drawing1.xml.rels'))).toContain('relationships/customXml');

    const reimported = await importXlsx(exported.blob, { makeId });
    expect(reimported.report.has(exchangeCodes.drawings)).toBe(false);
    expect(reimported.report.has(exchangeCodes.ink)).toBe(false);
    const strokes = reimported.document.sheets[0]!.inkStrokes ?? [];
    expect(strokes).toHaveLength(2);
    expect(strokes[0]!.tool).toBe('pen');
    expect(strokes[0]!.colorRgb).toBe('FF3300');
    expect(strokes[0]!.name).toBe('Signature');
    expect(strokes[1]!.tool).toBe('highlighter');
    expect(strokes[1]!.colorRgb).toBe('00FF00');
    expect(strokes[1]!.opacity).toBeCloseTo(0.4, 2);

    // Special effect brushes still report approximate export warning
    const galaxyDoc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        inkStrokes: [{ ...pen, effect: 'galaxy' }],
      }],
    };
    const galaxyExport = await writeXlsx(galaxyDoc);
    expect(galaxyExport.report.has(exchangeCodes.ink)).toBe(true);
  });
});
