import { describe, expect, it } from 'vitest';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import type { PictureObject, ShapeObject } from '../../src/core/drawing';
import { writeXlsx } from '../../src/persistence/xlsx/xlsx-export';
import { importXlsx } from '../../src/persistence/xlsx/xlsx-import';
import { exchangeCodes } from '../../src/persistence/xlsx/xlsx-report';

const png1x1Base64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

describe('XLSX 3D drawings round-trip (<a:scene3d> & <a:sp3d>)', () => {
  it('exports and re-imports full 3D extrusion, bevels, contour, materials, light rig, and camera without loss warnings', async () => {
    let counter = 0;
    const makeId = () => `00000000-0000-4000-8000-${String(++counter).padStart(12, '0')}`;
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const mediaId = makeId();

    const doc: WorkbookDocument = {
      ...base,
      media: [{
        id: mediaId,
        mimeType: 'image/png',
        dataBase64: png1x1Base64,
        width: 1,
        height: 1,
        fileName: 'pixel.png',
      }],
      drawings: [
        {
          kind: 'shape',
          id: makeId(),
          name: 'Extruded Shape',
          preset: 'roundRect',
          placement: { sheetId, row: 2, column: 2, offsetX: 8, offsetY: 6, width: 160, height: 100 },
          fill: { kind: 'solid', colorRgb: '4472C4' },
          effects: {
            bevel: 'soft-round',
            rotation3d: 'persp-right',
            format3d: {
              topBevel: { preset: 'soft-round', widthPt: 8, heightPt: 4 },
              bottomBevel: { preset: 'art-deco', widthPt: 5, heightPt: 2.5 },
              extrusionH: 24,
              extrusionColorRgb: '1F3864',
              contourW: 1.5,
              contourColorRgb: 'FFC000',
              material: 'metal',
              lightRig: 'harsh',
              lightDir: 'tl',
              lightAngle: 60,
              rotX: 22,
              rotY: 38,
              rotZ: 12,
              fov: 55,
              distanceFromGroundPt: 10,
              cameraPreset: 'persp-right',
            },
          },
        } satisfies ShapeObject,
        {
          kind: 'picture',
          id: makeId(),
          name: 'Extruded Picture',
          mediaId,
          placement: { sheetId, row: 8, column: 2, offsetX: 0, offsetY: 0, width: 120, height: 90 },
          effects: {
            format3d: {
              topBevel: { preset: 'circle', widthPt: 6, heightPt: 3 },
              extrusionH: 15,
              extrusionColorRgb: '44546A',
              material: 'plastic',
              lightRig: 'morning',
              lightDir: 'tr',
              rotX: 18,
              rotY: 340,
              fov: 45,
            },
          },
        } satisfies PictureObject,
      ],
    };

    const exported = await writeXlsx(doc);
    const { document: reimported, report } = await importXlsx(exported.blob);

    expect(report.has(exchangeCodes.drawings)).toBe(false);
    expect(reimported.drawings).toHaveLength(2);

    const shape = reimported.drawings!.find(d => d.name === 'Extruded Shape') as ShapeObject;
    expect(shape).toBeDefined();
    expect(shape.effects?.format3d).toEqual({
      topBevel: { preset: 'soft-round', widthPt: 8, heightPt: 4 },
      bottomBevel: { preset: 'art-deco', widthPt: 5, heightPt: 2.5 },
      extrusionH: 24,
      extrusionColorRgb: '1F3864',
      contourW: 1.5,
      contourColorRgb: 'FFC000',
      material: 'metal',
      lightRig: 'harsh',
      lightDir: 'tl',
      lightAngle: 60,
      rotX: 22,
      rotY: 38,
      rotZ: 12,
      fov: 55,
      distanceFromGroundPt: 10,
      cameraPreset: 'persp-right',
    });

    const pic = reimported.drawings!.find(d => d.name === 'Extruded Picture') as PictureObject;
    expect(pic).toBeDefined();
    expect(pic.effects?.format3d).toEqual({
      topBevel: { preset: 'circle', widthPt: 6, heightPt: 3 },
      extrusionH: 15,
      extrusionColorRgb: '44546A',
      material: 'plastic',
      lightRig: 'morning',
      lightDir: 'tr',
      rotX: 18,
      rotY: 340,
      fov: 45,
    });
  });
});
