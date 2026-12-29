import { deflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import {
  adjustDrawingPlacementForAxisEdit,
  decodeBase64Bytes,
  encodeBase64Bytes,
  inspectMediaBytes,
  mediaLimits,
  nextConnectorName,
  nextShapeName,
  sanitizeSvgText,
  type ConnectorObject,
  type DrawingPlacement,
  type PictureObject,
  type ShapeObject,
} from '../../src/core/drawing';
import {
  buildConnectorSvgPath,
  buildShapeSvgPaths,
  getConnectorAdjustmentHandle,
  getShapeAdjustmentHandles,
  normalizeConnectorEndpoints,
  rotateDeltaToLocal,
  rotateDeltaToWorld,
  rotatedResizeCursor,
  shapeGalleryCategories,
  shapePresets,
  snapConnectorAngle,
  updateConnectorAdjustmentFromPoint,
  updateShapeAdjustmentsFromPoint,
} from '../../src/core/shape-geometry';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';
import {
  drawingLogicalRect,
  drawingPlacementFromRect,
  drawingScreenRect,
} from '../../src/grid/figure-geometry';
import { GridAxis } from '../../src/grid/grid-geometry';

const crcTable = new Uint32Array(256);
for (let n = 0; n < 256; n++) {
  let c = n;
  for (let k = 0; k < 8; k++) c = (c & 1) ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  crcTable[n] = c >>> 0;
}

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = crcTable[(crc ^ byte) & 0xff]! ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

function makePngChunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length, false);
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
  out.set(data, 8);
  view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)), false);
  return out;
}

export function makeTestPngBytes(width: number, height: number): Uint8Array {
  const sig = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = new Uint8Array(13);
  const ihdrView = new DataView(ihdr.buffer);
  ihdrView.setUint32(0, width, false);
  ihdrView.setUint32(4, height, false);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  const rawScanlines = new Uint8Array(height * (1 + width * 4));
  const idatData = deflateSync(rawScanlines);
  const chunks = [
    sig,
    makePngChunk('IHDR', ihdr),
    makePngChunk('IDAT', new Uint8Array(idatData)),
    makePngChunk('IEND', new Uint8Array(0)),
  ];
  const total = chunks.reduce((sum, c) => sum + c.length, 0);
  const result = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    result.set(c, offset);
    offset += c.length;
  }
  return result;
}

export function makeTestJpegBytes(width: number, height: number): Uint8Array {
  return new Uint8Array([
    0xff, 0xd8, // SOI
    0xff, 0xc0, 0x00, 0x11, 0x08,
    (height >>> 8) & 0xff, height & 0xff,
    (width >>> 8) & 0xff, width & 0xff,
    0x03, 0x01, 0x11, 0x00, 0x02, 0x11, 0x01, 0x03, 0x11, 0x01,
    0xff, 0xd9, // EOI
  ]);
}

export function makeTestWebpLosslessBytes(width: number, height: number): Uint8Array {
  const out = new Uint8Array(25);
  out.set([0x52, 0x49, 0x46, 0x46], 0); // RIFF
  const view = new DataView(out.buffer);
  view.setUint32(4, 17, true);
  out.set([0x57, 0x45, 0x42, 0x50], 8); // WEBP
  out.set([0x56, 0x50, 0x38, 0x4c], 12); // VP8L
  view.setUint32(16, 5, true);
  out[20] = 0x2f;
  const packed = ((width - 1) & 0x3fff) | (((height - 1) & 0x3fff) << 14);
  view.setUint32(21, packed >>> 0, true);
  return out;
}

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('drawing media validation and SVG sanitization', () => {
  it('parses PNG, JPEG, and WebP headers and dimensions accurately', () => {
    const png = inspectMediaBytes('image/png', makeTestPngBytes(120, 80));
    expect(png).toEqual({ width: 120, height: 80 });

    const jpg = inspectMediaBytes('image/jpeg', makeTestJpegBytes(320, 240));
    expect(jpg).toEqual({ width: 320, height: 240 });

    const webp = inspectMediaBytes('image/webp', makeTestWebpLosslessBytes(64, 48));
    expect(webp).toEqual({ width: 64, height: 48 });
  });

  it('rejects malformed, truncated, and oversized raster payloads', () => {
    expect(() => inspectMediaBytes('image/png', new Uint8Array([1, 2, 3, 4]))).toThrow();
    expect(() => inspectMediaBytes('image/jpeg', new Uint8Array([0xff, 0xd8, 0xff, 0xd9]))).toThrow();
    expect(() => inspectMediaBytes('image/webp', new Uint8Array([0x52, 0x49, 0x46, 0x46]))).toThrow();

    const oversizedJpg = makeTestJpegBytes(16385, 100);
    expect(() => inspectMediaBytes('image/jpeg', oversizedJpg)).toThrow();

    const oversizedBytes = new Uint8Array(mediaLimits.maxSvgBytes + 1);
    expect(() => inspectMediaBytes('image/svg+xml', oversizedBytes)).toThrow();
    expect(() => decodeBase64Bytes('not*valid*base64')).toThrow();
  });

  it('sanitizes dangerous SVG scripts, event handlers, foreignObject, and external URLs while rejecting DTDs', () => {
    const dirtySvg = `<svg xmlns="http://www.w3.org/2000/svg" width="160" height="90" onload="alert(1)">
      <script>alert('xss')</script>
      <foreignObject width="10" height="10"><div>hi</div></foreignObject>
      <a href="https://evil.example/payload"><rect x="0" y="0" width="80" height="40" fill="red" onclick="steal()" /></a>
      <image xlink:href="javascript:alert(2)" width="20" height="20" />
      <rect style="fill: url(https://evil.example/bg.png)" x="10" y="10" width="30" height="30" />
    </svg>`;

    const result = sanitizeSvgText(dirtySvg);
    expect(result.width).toBe(160);
    expect(result.height).toBe(90);
    expect(result.sanitized).not.toMatch(/<script/iu);
    expect(result.sanitized).not.toMatch(/foreignObject/iu);
    expect(result.sanitized).not.toMatch(/\bonload=/iu);
    expect(result.sanitized).not.toMatch(/\bonclick=/iu);
    expect(result.sanitized).not.toMatch(/javascript:/iu);
    expect(result.sanitized).not.toMatch(/https:\/\/evil\.example/iu);
    expect(result.sanitized).toContain('<rect');

    expect(() => sanitizeSvgText('<!DOCTYPE svg><svg></svg>')).toThrow();
    expect(() => sanitizeSvgText('<div>not an svg</div>')).toThrow();
  });

  it('accepts clean SVG using viewBox dimensions when width/height are omitted', () => {
    const clean = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 220 110"><circle cx="55" cy="55" r="40" fill="#4ea1ff"/></svg>';
    const bytes = new TextEncoder().encode(clean);
    const inspected = inspectMediaBytes('image/svg+xml', bytes);
    expect(inspected.width).toBe(220);
    expect(inspected.height).toBe(110);
    expect(inspected.sanitizedBytes).toBeDefined();
  });
});

describe('workbook drawing validation and geometry helpers', () => {
  it('validates media and drawing invariants on WorkbookDocument', () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const mediaId = makeId();
    const drawingId = makeId();
    const pngBase64 = encodeBase64Bytes(makeTestPngBytes(100, 50));

    const validDoc: WorkbookDocument = {
      ...base,
      media: [{ id: mediaId, mimeType: 'image/png', dataBase64: pngBase64, width: 100, height: 50 }],
      drawings: [{
        kind: 'picture',
        id: drawingId,
        name: 'Picture 1',
        mediaId,
        placement: { sheetId, row: 2, column: 2, offsetX: 4, offsetY: 6, width: 100, height: 50, mode: 'moveAndSize', zIndex: 1 },
        lockAspectRatio: true,
        crop: { top: 0.1, right: 0.1, bottom: 0.1, left: 0.1 },
        border: { colorRgb: '4EA1FF', width: 1.5, dash: 'solid' },
        opacity: 0.85,
        altText: 'Chart icon',
        decorative: false,
        adjustments: {
          sharpness: 25,
          brightness: 20,
          contrast: -20,
          saturation: 200,
          temperature: 7200,
          recolor: 'sepia',
          artisticEffect: 'marker',
        },
        effects: {
          preset: 'preset-1',
          shadow: 'outer-br',
          reflection: 'tight-touch',
          glow: { colorRgb: '4EA1FF', size: 8 },
          softEdges: 5,
          bevel: 'circle',
          rotation3d: 'persp-front',
          borderRadius: '12px',
        },
      }],
    };
    expect(() => validateWorkbook(validDoc)).not.toThrow();

    const validPicture = validDoc.drawings![0]! as PictureObject;

    // Invalid adjustment range
    expect(() => validateWorkbook({
      ...validDoc,
      drawings: [{ ...validPicture, adjustments: { brightness: 150 } }],
    })).toThrow();

    // Invalid glow color
    expect(() => validateWorkbook({
      ...validDoc,
      drawings: [{ ...validPicture, effects: { glow: { colorRgb: 'bad', size: 5 } } }],
    })).toThrow();

    // Missing media reference
    expect(() => validateWorkbook({
      ...validDoc,
      media: [],
    })).toThrow();

    // Overlapping crop margins
    expect(() => validateWorkbook({
      ...validDoc,
      drawings: [{ ...validPicture, crop: { top: 0.6, right: 0, bottom: 0.4, left: 0 } }],
    })).toThrow();

    // Out-of-bounds dimensions
    expect(() => validateWorkbook({
      ...validDoc,
      drawings: [{
        ...validPicture,
        placement: { ...validPicture.placement, width: 8 },
      }],
    })).toThrow();

    // Duplicate names
    const d2 = makeId();
    expect(() => validateWorkbook({
      ...validDoc,
      drawings: [
        validPicture,
        { ...validPicture, id: d2, name: 'picture 1' },
      ],
    })).toThrow();
  });

  it('generates SVG geometry for every shape preset and connector routing and validates shapes/connectors', () => {
    expect(shapeGalleryCategories.map(c => c.label)).toEqual([
      'Lines',
      'Rectangles',
      'Basic Shapes',
      'Block Arrows',
      'Equation Shapes',
      'Flowchart',
      'Stars and Banners',
      'Callouts',
    ]);
    for (const preset of shapePresets) {
      const geom = buildShapeSvgPaths(preset, 120, 80);
      expect(geom.paths.length).toBeGreaterThan(0);
      for (const seg of geom.paths) {
        expect(seg.d.length).toBeGreaterThan(2);
      }
    }

    expect(buildShapeSvgPaths('cloud', 160, 100).paths.filter(p => p.noFill).length).toBeGreaterThanOrEqual(1);
    expect(buildShapeSvgPaths('cloudCallout', 180, 140).paths.length).toBeGreaterThanOrEqual(5);
    expect(buildShapeSvgPaths('verticalScroll', 120, 180).paths.filter(p => p.shade === 'darken').length).toBeGreaterThanOrEqual(1);
    expect(buildShapeSvgPaths('horizontalScroll', 220, 120).paths.filter(p => p.shade === 'darken').length).toBeGreaterThanOrEqual(1);

    expect(buildConnectorSvgPath('straight', 0, 0, 100, 50)).toContain('L 100 50');
    expect(buildConnectorSvgPath('elbow', 0, 0, 100, 50)).toContain('L 50 0 L 50 50 L 100 50');
    expect(buildConnectorSvgPath('curved', 0, 0, 100, 50)).toContain('C ');

    const snapped = snapConnectorAngle(100, 8);
    expect(Math.abs(snapped.dy)).toBeLessThan(0.01);

    const norm = normalizeConnectorEndpoints(20, 40, 140, 40);
    expect(norm.rect.width).toBe(120);
    expect(norm.rect.height).toBe(16);
    expect(norm.startPoint).toEqual({ x: 0, y: 0.5 });
    expect(norm.endPoint).toEqual({ x: 1, y: 0.5 });

    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const shape: ShapeObject = {
      kind: 'shape',
      id: makeId(),
      name: nextShapeName(base, 'roundRect'),
      preset: 'roundRect',
      placement: { sheetId, row: 2, column: 2, offsetX: 10, offsetY: 5, width: 140, height: 80 },
      fill: { kind: 'solid', colorRgb: '4472C4' },
      outline: { colorRgb: '2F5597', width: 1.5, dash: 'dash' },
      text: 'Hello Shape',
      textStyle: { fontFamily: 'Calibri', fontSize: 12, bold: true, colorRgb: 'FFFFFF', align: 'center', verticalAlign: 'middle' },
    };
    const connector: ConnectorObject = {
      kind: 'connector',
      id: makeId(),
      name: nextConnectorName(base, 'elbow'),
      routing: 'elbow',
      placement: { sheetId, row: 3, column: 4, offsetX: 0, offsetY: 0, width: 120, height: 60 },
      startPoint: { x: 0, y: 0 },
      endPoint: { x: 1, y: 1 },
      startArrow: 'none',
      endArrow: 'triangle',
      outline: { colorRgb: '5B9BD5', width: 2, dash: 'solid' },
    };
    expect(() => validateWorkbook({ ...base, drawings: [shape, connector] })).not.toThrow();
    expect(() => validateWorkbook({
      ...base,
      drawings: [{ ...shape, textStyle: { fontSize: 200 } }],
    })).toThrow();
    expect(() => validateWorkbook({
      ...base,
      drawings: [{ ...connector, endPoint: { x: 1.5, y: 0 } }],
    })).toThrow();
  });

  it('computes logical/screen rects and adjusts anchors for axis edits across placement modes', () => {
    const rows = new GridAxis(1000, 26, [], 1, 0);
    const cols = new GridAxis(100, 96, [], 1, 0);
    const placement: DrawingPlacement = {
      sheetId: '00000000-0000-4000-8000-000000000001',
      row: 3,
      column: 2,
      offsetX: 12,
      offsetY: 8,
      width: 120,
      height: 80,
      mode: 'moveAndSize',
    };

    const logical = drawingLogicalRect(placement, rows, cols, 1)!;
    expect(logical).toEqual({ x: 96 + 12, y: 52 + 8, width: 120, height: 80 });

    const screen = drawingScreenRect(placement, rows, cols, 1, 20, 10, 44, 26)!;
    expect(screen).toEqual({ x: 44 + 96 - 20 + 12, y: 26 + 52 - 10 + 8, width: 120, height: 80 });

    const roundTripped = drawingPlacementFromRect(logical, rows, cols, 1);
    expect(roundTripped).toEqual({ row: 3, column: 2, offsetX: 12, offsetY: 8, width: 120, height: 80 });

    expect(adjustDrawingPlacementForAxisEdit(placement, 'row', 2, 3, 26).row).toBe(6);
    expect(adjustDrawingPlacementForAxisEdit(placement, 'row', 4, 3, 26).row).toBe(3);
    expect(adjustDrawingPlacementForAxisEdit(placement, 'column', 1, -1, 96).column).toBe(1);
    expect(adjustDrawingPlacementForAxisEdit({ ...placement, mode: 'moveOnly' }, 'row', 1, 2, 26).row).toBe(5);
    expect(adjustDrawingPlacementForAxisEdit({ ...placement, mode: 'freeFloating' }, 'row', 1, 2, 26).row).toBe(3);
  });

  it('builds non-empty SVG geometry for every shape preset and computes parametric adjustment handles', () => {
    expect(shapePresets.length).toBeGreaterThanOrEqual(115);
    for (const preset of shapePresets) {
      const geom = buildShapeSvgPaths(preset, 120, 80);
      expect(geom.paths.length).toBeGreaterThan(0);
      for (const seg of geom.paths) {
        expect(seg.d.trim().length).toBeGreaterThan(5);
      }
    }

    // Arrow: Right follows ECMA-376 semantics: adj1 = shaft thickness (0.5 * h), adj2 = head length (0.5 * min(w, h)).
    const exampleArrow = buildShapeSvgPaths('rightArrow', 347, 140);
    expect(exampleArrow.paths[0]!.d).toContain('M 0 35 L 277 35 L 277 0 L 347 70 L 277 140 L 277 105 L 0 105 Z');
    const arrowHandles = getShapeAdjustmentHandles('rightArrow', 200, 100);
    expect(arrowHandles.map(h => h.key)).toEqual(['adj1', 'adj2']);
    const arrowUpdated = updateShapeAdjustmentsFromPoint('rightArrow', 'adj2', 40, 0, 200, 100);
    expect(arrowUpdated.adj2).toBeCloseTo(1.6, 2);
    expect(buildShapeSvgPaths('rightArrow', 200, 100, arrowUpdated).paths[0]!.d)
      .not.toBe(buildShapeSvgPaths('rightArrow', 200, 100).paths[0]!.d);

    // Every preset yields non-empty, NaN-free SVG paths at both wide and tall aspect ratios.
    for (const preset of shapePresets) {
      for (const [tw, th] of [[240, 80], [80, 240]] as const) {
        const g = buildShapeSvgPaths(preset, tw, th);
        expect(g.paths.length).toBeGreaterThan(0);
        for (const seg of g.paths) {
          expect(seg.d).not.toMatch(/NaN|Infinity|undefined/);
        }
      }
    }

    // Round rectangle corner radius handle (ECMA-376 uses ss = min(w, h) * adj)
    const rrHandles = getShapeAdjustmentHandles('roundRect', 100, 60);
    expect(rrHandles).toHaveLength(1);
    expect(rrHandles[0]!.key).toBe('adj1');
    const rrUpdated = updateShapeAdjustmentsFromPoint('roundRect', 'adj1', 25, 0, 100, 60);
    expect(rrUpdated.adj1).toBeCloseTo(25 / 60, 2);

    // Star 5-point inner radius handle
    const starHandles = getShapeAdjustmentHandles('star5', 100, 100);
    expect(starHandles.length).toBeGreaterThanOrEqual(1);
    const starUpdated = updateShapeAdjustmentsFromPoint('star5', starHandles[0]!.key, 50, 35, 100, 100);
    expect(starUpdated[starHandles[0]!.key]).toBeDefined();

    // Callout tail pointer handle (adj1 + adj2)
    const calloutHandles = getShapeAdjustmentHandles('wedgeRectCallout', 120, 80);
    expect(calloutHandles).toHaveLength(1);
    expect(calloutHandles[0]!.key).toBe('adj1');
    const calloutMoved = updateShapeAdjustmentsFromPoint('wedgeRectCallout', 'adj1', 100, 110, 120, 80);
    expect(calloutMoved.adj1).toBeDefined();
    expect(calloutMoved.adj2).toBeDefined();

    // Elbow & curved connector adjustment handles
    const elbowHandle = getConnectorAdjustmentHandle('elbow', 0, 0, 100, 80);
    expect(elbowHandle?.x).toBe(50);
    const nextElbow = updateConnectorAdjustmentFromPoint('elbow', 75, 40, 0, 0, 100, 80);
    expect(nextElbow.adj1).toBeCloseTo(0.75, 2);

    const curvedHandle = getConnectorAdjustmentHandle('curved', 0, 0, 100, 80);
    expect(curvedHandle).toBeDefined();
    const nextCurved = updateConnectorAdjustmentFromPoint('curved', 20, 40, 0, 0, 100, 80);
    expect(nextCurved.adj1).toBeCloseTo(0.2, 2);
  });

  it('audits all ECMA-376 presets at square, wide, and tall sizes including dragging every handle', () => {
    for (const preset of shapePresets) {
      for (const [w, h] of [[120, 120], [240, 80], [80, 240]] as const) {
        const geom = buildShapeSvgPaths(preset, w, h);
        expect(geom.paths.length).toBeGreaterThan(0);
        for (const seg of geom.paths) {
          expect(seg.d.trim().length).toBeGreaterThan(2);
          expect(seg.d).not.toMatch(/NaN|Infinity|undefined/);
        }
        const handles = getShapeAdjustmentHandles(preset, w, h);
        for (const handle of handles) {
          const updated = updateShapeAdjustmentsFromPoint(preset, handle.key, handle.x + 12, handle.y + 8, w, h);
          const reeval = buildShapeSvgPaths(preset, w, h, updated);
          expect(reeval.paths.length).toBeGreaterThan(0);
          for (const seg of reeval.paths) {
            expect(seg.d).not.toMatch(/NaN|Infinity|undefined/);
          }
        }
      }
    }
  });

  it('closes non-circular arcTo chains cleanly for cloud and cloudCallout with inner creases inside bounds', () => {
    for (const preset of ['cloud', 'cloudCallout'] as const) {
      const geom = buildShapeSvgPaths(preset, 300, 180);
      const outer = geom.paths[0]!.d;
      const startMatch = /^M\s+(-?[\d.]+)\s+(-?[\d.]+)/.exec(outer)!;
      const sx = Number(startMatch[1]);
      const sy = Number(startMatch[2]);
      const arcEnds = [...outer.matchAll(/A\s+[\d.]+\s+[\d.]+\s+0\s+[01]\s+[01]\s+(-?[\d.]+)\s+(-?[\d.]+)/g)]
        .map(m => [Number(m[1]), Number(m[2])] as const);
      const [ex, ey] = arcEnds.at(-1)!;
      expect(Math.hypot(ex - sx, ey - sy)).toBeLessThan(2);

      const outerPts = [[sx, sy] as const, ...arcEnds];
      const minX = Math.min(...outerPts.map(p => p[0]));
      const maxX = Math.max(...outerPts.map(p => p[0]));
      const minY = Math.min(...outerPts.map(p => p[1]));
      const maxY = Math.max(...outerPts.map(p => p[1]));

      const creases = geom.paths.find(p => p.noFill)!;
      const creasePts = [
        ...[...creases.d.matchAll(/M\s+(-?[\d.]+)\s+(-?[\d.]+)/g)].map(m => [Number(m[1]), Number(m[2])] as const),
        ...[...creases.d.matchAll(/A\s+[\d.]+\s+[\d.]+\s+0\s+[01]\s+[01]\s+(-?[\d.]+)\s+(-?[\d.]+)/g)].map(m => [Number(m[1]), Number(m[2])] as const),
      ];
      for (const [cx, cy] of creasePts) {
        expect(cx).toBeGreaterThanOrEqual(minX - 1);
        expect(cx).toBeLessThanOrEqual(maxX + 1);
        expect(cy).toBeGreaterThanOrEqual(minY - 1);
        expect(cy).toBeLessThanOrEqual(maxY + 1);
      }
    }
  });

  it('rotates resize cursors and drag deltas for all 8 handles across angles', () => {
    expect(rotatedResizeCursor('top', 0)).toBe('ns-resize');
    expect(rotatedResizeCursor('bottom', 0)).toBe('ns-resize');
    expect(rotatedResizeCursor('left', 0)).toBe('ew-resize');
    expect(rotatedResizeCursor('right', 0)).toBe('ew-resize');
    expect(rotatedResizeCursor('top-left', 0)).toBe('nwse-resize');
    expect(rotatedResizeCursor('bottom-right', 0)).toBe('nwse-resize');
    expect(rotatedResizeCursor('top-right', 0)).toBe('nesw-resize');
    expect(rotatedResizeCursor('bottom-left', 0)).toBe('nesw-resize');

    expect(rotatedResizeCursor('top', 90)).toBe('ew-resize');
    expect(rotatedResizeCursor('right', 90)).toBe('ns-resize');
    expect(rotatedResizeCursor('top-left', 90)).toBe('nesw-resize');
    expect(rotatedResizeCursor('top-right', 90)).toBe('nwse-resize');

    expect(rotatedResizeCursor('top', 45)).toBe('nesw-resize');
    expect(rotatedResizeCursor('top', 135)).toBe('nwse-resize');
    expect(rotatedResizeCursor('top', 180)).toBe('ns-resize');
    expect(rotatedResizeCursor('top', 270)).toBe('ew-resize');
    expect(rotatedResizeCursor('top', -90)).toBe('ew-resize');
    expect(rotatedResizeCursor('top', 360)).toBe('ns-resize');

    const local90 = rotateDeltaToLocal(10, 0, 90);
    expect(local90.dx).toBeCloseTo(0);
    expect(local90.dy).toBeCloseTo(-10);

    const world90 = rotateDeltaToWorld(local90.dx, local90.dy, 90);
    expect(world90.dx).toBeCloseTo(10);
    expect(world90.dy).toBeCloseTo(0);

    const local270 = rotateDeltaToLocal(0, 15, 270);
    expect(local270.dx).toBeCloseTo(-15);
    expect(local270.dy).toBeCloseTo(0);
    const roundTrip = rotateDeltaToWorld(local270.dx, local270.dy, 270);
    expect(roundTrip.dx).toBeCloseTo(0);
    expect(roundTrip.dy).toBeCloseTo(15);
  });
});
