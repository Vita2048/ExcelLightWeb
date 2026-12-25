import { describe, expect, it } from 'vitest';
import {
  buildChiselHighlighterPath,
  distancePointToSegment,
  flipInkPoints,
  hitTestInkStroke,
  inkLimits,
  inkSelectionBounds,
  inkStrokeBounds,
  nextInkName,
  pointInPolygon,
  rotateInkPoints,
  scaleInkPoints,
  simplifyInkPoints,
  strokeInLasso,
  strokeIntersectsSegment,
  translateInkPoints,
  type InkStroke,
} from '../../src/core/ink';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';
import { parseInkMlPart } from '../../src/persistence/xlsx/xlsx-ink';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function sampleStroke(id: string, overrides?: Partial<InkStroke>): InkStroke {
  return {
    id,
    name: 'Ink 1',
    tool: 'pen',
    colorRgb: 'EF4444',
    width: 4,
    opacity: 1,
    points: [
      { x: 20, y: 20 },
      { x: 60, y: 20 },
      { x: 60, y: 60 },
    ],
    zIndex: 1,
    ...overrides,
  };
}

describe('ink geometry, hit-testing, and validation', () => {
  it('computes stroke and selection bounds with stroke-width padding', () => {
    const s1 = sampleStroke('00000000-0000-4000-8000-000000000010');
    const b1 = inkStrokeBounds(s1);
    expect(b1).toEqual({ x: 16, y: 16, width: 48, height: 48 });

    const s2 = sampleStroke('00000000-0000-4000-8000-000000000011', {
      points: [{ x: 100, y: 100 }],
      width: 2,
    });
    const b2 = inkStrokeBounds(s2);
    expect(b2.x).toBe(96);
    expect(b2.y).toBe(96);
    expect(b2.width).toBeGreaterThanOrEqual(8);
    expect(b2.height).toBeGreaterThanOrEqual(8);

    const combined = inkSelectionBounds([s1, s2]);
    expect(combined).toEqual({ x: 16, y: 16, width: 88, height: 88 });
    expect(inkSelectionBounds([])).toBeUndefined();
  });

  it('translates, scales, rotates, and flips ink points safely within >= 0', () => {
    const pts = [
      { x: 10, y: 10 },
      { x: 30, y: 30 },
    ];
    expect(translateInkPoints(pts, 15, -5)).toEqual([
      { x: 25, y: 5 },
      { x: 45, y: 25 },
    ]);
    expect(translateInkPoints(pts, -20, -20)).toEqual([
      { x: 0, y: 0 },
      { x: 10, y: 10 },
    ]);

    const scaled = scaleInkPoints(pts, { x: 10, y: 10, width: 20, height: 20 }, { x: 20, y: 30, width: 40, height: 60 });
    expect(scaled).toEqual([
      { x: 20, y: 30 },
      { x: 60, y: 90 },
    ]);

    const rotated = rotateInkPoints(pts, 20, 20, 90);
    expect(rotated[0]!.x).toBeCloseTo(30, 1);
    expect(rotated[0]!.y).toBeCloseTo(10, 1);
    expect(rotated[1]!.x).toBeCloseTo(10, 1);
    expect(rotated[1]!.y).toBeCloseTo(30, 1);

    expect(flipInkPoints(pts, 20, 20, 'horizontal')).toEqual([
      { x: 30, y: 10 },
      { x: 10, y: 30 },
    ]);
    expect(flipInkPoints(pts, 20, 20, 'vertical')).toEqual([
      { x: 10, y: 30 },
      { x: 30, y: 10 },
    ]);
  });

  it('performs accurate hit-testing, eraser segment intersection, and lasso containment', () => {
    const s = sampleStroke('00000000-0000-4000-8000-000000000012');
    expect(distancePointToSegment(40, 23, 20, 20, 60, 20)).toBe(3);
    expect(hitTestInkStroke(s, 40, 23)).toBe(true);
    expect(hitTestInkStroke(s, 40, 50)).toBe(false);

    expect(strokeIntersectsSegment(s, 40, 5, 40, 35, 4)).toBe(true);
    expect(strokeIntersectsSegment(s, 100, 100, 120, 120, 4)).toBe(false);

    const boxPoly = [
      { x: 10, y: 10 },
      { x: 70, y: 10 },
      { x: 70, y: 70 },
      { x: 10, y: 70 },
    ];
    expect(pointInPolygon(30, 30, boxPoly)).toBe(true);
    expect(pointInPolygon(90, 90, boxPoly)).toBe(false);
    expect(strokeInLasso(s, boxPoly)).toBe(true);

    const farStroke = sampleStroke('00000000-0000-4000-8000-000000000013', {
      points: [{ x: 200, y: 200 }, { x: 240, y: 240 }],
    });
    expect(strokeInLasso(farStroke, boxPoly)).toBe(false);
  });

  it('simplifies dense ink points and picks unique default names', () => {
    const dense = Array.from({ length: 100 }, (_, i) => ({ x: i * 0.2, y: 10 }));
    const simplified = simplifyInkPoints(dense, 2);
    expect(simplified.length).toBeLessThan(dense.length);
    expect(simplified[0]).toEqual({ x: 0, y: 10 });
    expect(simplified.at(-1)!.x).toBeCloseTo(19.8, 2);

    const name = nextInkName([
      sampleStroke('00000000-0000-4000-8000-000000000014', { name: 'Ink 1' }),
      sampleStroke('00000000-0000-4000-8000-000000000015', { name: 'Ink 3' }),
    ]);
    expect(name).toBe('Ink 4');
  });

  it('validates ink strokes on SheetDocument and rejects invalid payloads', () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const validDoc: WorkbookDocument = {
      ...base,
      sheets: [
        {
          ...base.sheets[0]!,
          inkStrokes: [sampleStroke(makeId(), { effect: 'galaxy', dash: 'dash' })],
        },
      ],
    };
    expect(() => validateWorkbook(validDoc)).not.toThrow();

    const badColor: WorkbookDocument = {
      ...base,
      sheets: [
        {
          ...base.sheets[0]!,
          inkStrokes: [sampleStroke(makeId(), { colorRgb: 'ef4444' })],
        },
      ],
    };
    expect(() => validateWorkbook(badColor)).toThrow(/uppercase hex/i);

    const badWidth: WorkbookDocument = {
      ...base,
      sheets: [
        {
          ...base.sheets[0]!,
          inkStrokes: [sampleStroke(makeId(), { width: inkLimits.maxWidth + 5 })],
        },
      ],
    };
    expect(() => validateWorkbook(badWidth)).toThrow(/width/i);

    const emptyPoints: WorkbookDocument = {
      ...base,
      sheets: [
        {
          ...base.sheets[0]!,
          inkStrokes: [sampleStroke(makeId(), { points: [] })],
        },
      ],
    };
    expect(() => validateWorkbook(emptyPoints)).toThrow(/points/i);
  });

  it('builds a rectangular chisel-tip highlighter path whose horizontal span is wider than vertical thickness', () => {
    const single = buildChiselHighlighterPath([{ x: 50, y: 50 }], 20);
    expect(single).toContain('M 46.8 40.0');
    expect(single).toContain('L 53.2 60.0');

    const horiz = buildChiselHighlighterPath([{ x: 10, y: 50 }, { x: 110, y: 50 }], 20);
    expect(horiz).toContain('40.0');
    expect(horiz).toContain('60.0');

    const vert = buildChiselHighlighterPath([{ x: 50, y: 10 }, { x: 50, y: 110 }], 20);
    expect(vert).toContain('46.8 ');
    expect(vert).toContain('53.2 ');
  });

  it('imports InkML pencil brush using brush width rather than chisel height, while keeping highlighter max dimension', () => {
    const makeId = makeGuidFactory();
    const enc = new TextEncoder();
    const pencilXml = enc.encode(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML">' +
      '<inkml:definitions>' +
      '<inkml:brush xml:id="br0">' +
      '<inkml:brushProperty name="width" value="0.05" units="cm"/>' +
      '<inkml:brushProperty name="height" value="0.3" units="cm"/>' +
      '<inkml:brushProperty name="color" value="#849398"/>' +
      '<inkml:brushProperty name="ignorePressure" value="1"/>' +
      '<inkml:brushProperty name="inkEffects" value="pencil"/>' +
      '</inkml:brush>' +
      '</inkml:definitions>' +
      '<inkml:trace brushRef="#br0">0 0, 100 50, 200 100</inkml:trace>' +
      '</inkml:ink>',
    );
    const pencilStrokes = parseInkMlPart(
      pencilXml,
      { x: 10, y: 10, width: 100, height: 100 },
      { zIndex: 1, remainingStrokes: 10, remainingPoints: 1000 },
      makeId,
    );
    expect(pencilStrokes).toHaveLength(1);
    expect(pencilStrokes![0]!.tool).toBe('pencil');
    // 0.05 cm * (96/2.54) ≈ 1.89 px (NOT 0.3 cm ≈ 11.34 px)
    expect(pencilStrokes![0]!.width).toBeCloseTo(1.89, 1);

    const hlXml = enc.encode(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML">' +
      '<inkml:definitions>' +
      '<inkml:brush xml:id="br0">' +
      '<inkml:brushProperty name="width" value="0.3" units="cm"/>' +
      '<inkml:brushProperty name="height" value="0.6" units="cm"/>' +
      '<inkml:brushProperty name="color" value="#00F900"/>' +
      '<inkml:brushProperty name="tip" value="rectangle"/>' +
      '<inkml:brushProperty name="rasterOp" value="maskPen"/>' +
      '</inkml:brush>' +
      '</inkml:definitions>' +
      '<inkml:trace brushRef="#br0">0 0, 100 50, 200 100</inkml:trace>' +
      '</inkml:ink>',
    );
    const hlStrokes = parseInkMlPart(
      hlXml,
      { x: 10, y: 10, width: 100, height: 100 },
      { zIndex: 1, remainingStrokes: 10, remainingPoints: 1000 },
      makeId,
    );
    expect(hlStrokes).toHaveLength(1);
    expect(hlStrokes![0]!.tool).toBe('highlighter');
    expect(hlStrokes![0]!.width).toBeCloseTo(22.68, 1);
  });
});
