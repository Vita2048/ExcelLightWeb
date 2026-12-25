import { describe, expect, it } from 'vitest';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import type { ShapeObject } from '../../src/core/drawing';
import { writeXlsx } from '../../src/persistence/xlsx/xlsx-export';
import { importXlsx } from '../../src/persistence/xlsx/xlsx-import';
import { exchangeCodes } from '../../src/persistence/xlsx/xlsx-report';
import { textTransformPresets } from '../../src/features/drawings/text-effects';
import {
  evaluateTextWarpEnvelope,
  evaluateTextWarpHorizontal,
} from '../../src/features/drawings/text-warp-renderer';

describe('WordArt Transform presets and envelope math', () => {
  it('defines all 40 Excel transform presets (4 Follow Path + 36 Warp)', () => {
    const followPath = textTransformPresets.filter(p => p.group === 'followPath');
    const warp = textTransformPresets.filter(p => p.group === 'warp');
    expect(followPath).toHaveLength(4);
    expect(warp).toHaveLength(36);
    expect(followPath.length + warp.length).toBe(40);
  });

  it('produces valid [0, 1] envelopes with bottom > top across all 36 Warp presets', () => {
    const warp = textTransformPresets.filter(p => p.group === 'warp');
    const samples = [0, 0.25, 0.5, 0.75, 1];
    for (const preset of warp) {
      for (const t of samples) {
        const env = evaluateTextWarpEnvelope(preset.id, t);
        expect(Number.isFinite(env.top)).toBe(true);
        expect(Number.isFinite(env.bottom)).toBe(true);
        expect(env.top).toBeGreaterThanOrEqual(0);
        expect(env.bottom).toBeLessThanOrEqual(1);
        expect(env.bottom).toBeGreaterThan(env.top);
      }
    }

    // Curve Down bows downward through the middle
    const cdStart = evaluateTextWarpEnvelope('curve-down', 0);
    const cdMid = evaluateTextWarpEnvelope('curve-down', 0.5);
    const cdEnd = evaluateTextWarpEnvelope('curve-down', 1);
    expect(cdMid.bottom).toBeGreaterThan(cdStart.bottom);
    expect(cdMid.bottom).toBeGreaterThan(cdEnd.bottom);

    // Fade Up narrows horizontally near the top
    const fuTop = evaluateTextWarpHorizontal('fade-up', 0)!;
    const fuBottom = evaluateTextWarpHorizontal('fade-up', 1)!;
    expect(fuTop.right - fuTop.left).toBeLessThan(fuBottom.right - fuBottom.left);
  });

  it('round-trips previously missing <a:prstTxWarp> presets cleanly without drawing loss warnings', async () => {
    const presetsToTest = [
      'curve-down',
      'curve-up',
      'cascade-up',
      'cascade-down',
      'ring-inside',
      'ring-outside',
      'circle-pour',
      'button-pour',
      'double-wave-2',
    ] as const;

    let counter = 0;
    const makeId = () => `00000000-0000-4000-8000-${String(++counter).padStart(12, '0')}`;
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;

    const doc: WorkbookDocument = {
      ...base,
      drawings: presetsToTest.map((transform, idx) => ({
        kind: 'shape',
        id: makeId(),
        name: `Warp ${idx + 1}`,
        preset: 'rect',
        placement: { sheetId, row: idx + 1, column: 1, offsetX: 0, offsetY: 0, width: 160, height: 60 },
        text: 'Sample WordArt',
        textStyle: { fontSize: 16, bold: true, colorRgb: 'FFFFFF', transform },
      } satisfies ShapeObject)),
    };

    const exported = await writeXlsx(doc);
    const { document: reimported, report } = await importXlsx(exported.blob);

    expect(report.has(exchangeCodes.drawings)).toBe(false);
    expect(reimported.drawings).toHaveLength(presetsToTest.length);
    presetsToTest.forEach((transform, idx) => {
      const shape = reimported.drawings!.find(d => d.name === `Warp ${idx + 1}`) as ShapeObject;
      expect(shape).toBeDefined();
      expect(shape.textStyle?.transform).toBe(transform);
    });
  });
});
