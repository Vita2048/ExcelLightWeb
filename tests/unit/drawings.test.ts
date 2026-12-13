import { deflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import {
  adjustDrawingPlacementForAxisEdit,
  decodeBase64Bytes,
  encodeBase64Bytes,
  inspectMediaBytes,
  mediaLimits,
  sanitizeSvgText,
  type DrawingPlacement,
} from '../../src/core/drawing';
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

    // Invalid adjustment range
    expect(() => validateWorkbook({
      ...validDoc,
      drawings: [{ ...validDoc.drawings![0]!, adjustments: { brightness: 150 } }],
    })).toThrow();

    // Invalid glow color
    expect(() => validateWorkbook({
      ...validDoc,
      drawings: [{ ...validDoc.drawings![0]!, effects: { glow: { colorRgb: 'bad', size: 5 } } }],
    })).toThrow();

    // Missing media reference
    expect(() => validateWorkbook({
      ...validDoc,
      media: [],
    })).toThrow();

    // Overlapping crop margins
    expect(() => validateWorkbook({
      ...validDoc,
      drawings: [{ ...validDoc.drawings![0]!, crop: { top: 0.6, right: 0, bottom: 0.4, left: 0 } }],
    })).toThrow();

    // Out-of-bounds dimensions
    expect(() => validateWorkbook({
      ...validDoc,
      drawings: [{
        ...validDoc.drawings![0]!,
        placement: { ...validDoc.drawings![0]!.placement, width: 8 },
      }],
    })).toThrow();

    // Duplicate names
    const d2 = makeId();
    expect(() => validateWorkbook({
      ...validDoc,
      drawings: [
        validDoc.drawings![0]!,
        { ...validDoc.drawings![0]!, id: d2, name: 'picture 1' },
      ],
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
});
