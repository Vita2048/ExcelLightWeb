import { describe, expect, it } from 'vitest';
import {
  drawing3dBevelPresets,
  drawing3dLightRigs,
  drawing3dLightRigSpecs,
  drawing3dMaterials,
  drawing3dMaterialSpecs,
  hasTrue3dEffects,
  normalizeDrawing3dEffects,
  resolveEffective3d,
  rotation3dPresetParams,
} from '../../src/core/drawing-3d';
import { buildShapeSvgPaths } from '../../src/core/shape-geometry';
import { newWorkbook } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import {
  bevelProfiles,
  buildCameraMatrices,
  buildExtruded3dMesh,
  compute3dRenderPadding,
  svgPathToPolygons,
  triangulatePolygon,
} from '../../src/features/drawings/drawing-3d-mesh';

describe('drawing-3d core model', () => {
  it('defines 12 bevel presets, 11 materials, and 17 light rigs', () => {
    expect(drawing3dBevelPresets).toHaveLength(12);
    expect(drawing3dMaterials).toHaveLength(11);
    expect(drawing3dLightRigs).toHaveLength(17);

    for (const preset of drawing3dBevelPresets) {
      expect(bevelProfiles[preset].length).toBeGreaterThanOrEqual(2);
    }
    for (const mat of drawing3dMaterials) {
      expect(drawing3dMaterialSpecs[mat].label.length).toBeGreaterThan(0);
    }
    for (const rig of drawing3dLightRigs) {
      expect(drawing3dLightRigSpecs[rig].lights.length).toBeGreaterThan(0);
    }
    expect(Object.keys(rotation3dPresetParams).length).toBe(25);
  });

  it('normalizes 3D effects and strips empty or zeroed entries', () => {
    expect(normalizeDrawing3dEffects({})).toBeUndefined();
    expect(normalizeDrawing3dEffects({
      extrusionH: 0,
      rotX: 360,
      rotY: 0,
      rotZ: -360,
      fov: 0,
      topBevel: { preset: 'circle', widthPt: 0, heightPt: 0 },
    })).toBeUndefined();

    const norm = normalizeDrawing3dEffects({
      topBevel: { preset: 'soft-round', widthPt: 8.126, heightPt: 4 },
      bottomBevel: { preset: 'angle', widthPt: 3, heightPt: 2 },
      extrusionH: 24.5,
      extrusionColorRgb: 'a1b2c3',
      contourW: 1.5,
      contourColorRgb: '112233',
      material: 'metal',
      lightRig: 'harsh',
      lightDir: 'tl',
      lightAngle: 375,
      rotX: -20,
      rotY: 400,
      rotZ: 15,
      fov: 45,
      distanceFromGroundPt: 12,
      cameraPreset: 'persp-front',
    });

    expect(norm).toEqual({
      topBevel: { preset: 'soft-round', widthPt: 8.13, heightPt: 4 },
      bottomBevel: { preset: 'angle', widthPt: 3, heightPt: 2 },
      extrusionH: 24.5,
      extrusionColorRgb: 'A1B2C3',
      contourW: 1.5,
      contourColorRgb: '112233',
      material: 'metal',
      lightRig: 'harsh',
      lightDir: 'tl',
      lightAngle: 15,
      rotX: 340,
      rotY: 40,
      rotZ: 15,
      fov: 45,
      distanceFromGroundPt: 12,
      cameraPreset: 'persp-front',
    });
  });

  it('distinguishes flat 2D bevel/rotation3d from true 3D format3d', () => {
    expect(hasTrue3dEffects(undefined)).toBe(false);
    expect(hasTrue3dEffects({ bevel: 'circle' })).toBe(false);
    expect(hasTrue3dEffects({ rotation3d: 'iso-left-down' })).toBe(false);
    // Flat front-facing topBevel with default camera/lighting/material stays on crisp SVG bevel path
    expect(hasTrue3dEffects({
      format3d: {
        topBevel: { preset: 'circle', widthPt: 6, heightPt: 2 },
        lightRig: 'threePt',
        lightDir: 't',
        material: 'warmMatte',
      },
    })).toBe(false);
    expect(hasTrue3dEffects({ format3d: { extrusionH: 18 } })).toBe(true);
    expect(hasTrue3dEffects({ format3d: { bottomBevel: { preset: 'angle', widthPt: 4, heightPt: 2 } } })).toBe(true);
    expect(hasTrue3dEffects({ format3d: { contourW: 1.5 } })).toBe(true);
    expect(hasTrue3dEffects({ format3d: { material: 'metal' } })).toBe(true);
    expect(hasTrue3dEffects({ format3d: { lightRig: 'harsh' } })).toBe(true);
    expect(hasTrue3dEffects({ format3d: { distanceFromGroundPt: 10 } })).toBe(true);
    // Flat 3D rotation without extrusion/material/lighting stays on crisp vector SVG + CSS 3D transform
    expect(hasTrue3dEffects({ format3d: { rotX: 20 } })).toBe(false);
    expect(hasTrue3dEffects({ format3d: { cameraPreset: 'off-axis-2-left' } })).toBe(false);

    const camResolved = resolveEffective3d({ format3d: { cameraPreset: 'off-axis-2-left' } });
    expect(camResolved.rotX).toBe(18);
    expect(camResolved.rotY).toBe(335);
    expect(camResolved.rotZ).toBe(348);

    const resolved = resolveEffective3d({
      bevel: 'angle',
      rotation3d: 'persp-front',
      format3d: { extrusionH: 12 },
    });
    expect(resolved.topBevel).toEqual({ preset: 'angle', widthPt: 6, heightPt: 2 });
    expect(resolved.rotX).toBe(15);
    expect(resolved.fov).toBe(45);
    expect(resolved.extrusionH).toBe(12);
  });

  it('validates format3d bounds and rejects invalid values', () => {
    let counter = 0;
    const makeId = () => `00000000-0000-4000-8000-${String(++counter).padStart(12, '0')}`;
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;

    const validDoc = {
      ...base,
      drawings: [{
        kind: 'shape' as const,
        id: makeId(),
        name: 'Cube 1',
        preset: 'rect' as const,
        placement: { sheetId, row: 1, column: 1, offsetX: 0, offsetY: 0, width: 120, height: 80 },
        effects: {
          format3d: {
            extrusionH: 20,
            extrusionColorRgb: '2F5597',
            material: 'metal' as const,
            lightRig: 'threePt' as const,
            rotX: 25,
            fov: 45,
          },
        },
      }],
    };
    expect(() => validateWorkbook(validDoc)).not.toThrow();

    const badMat = {
      ...validDoc,
      drawings: [{
        ...validDoc.drawings[0]!,
        effects: { format3d: { material: 'diamond' as never } },
      }],
    };
    expect(() => validateWorkbook(badMat)).toThrow(/material/i);

    const badFov = {
      ...validDoc,
      drawings: [{
        ...validDoc.drawings[0]!,
        effects: { format3d: { fov: 180 } },
      }],
    };
    expect(() => validateWorkbook(badFov)).toThrow(/fov/i);

    const badColor = {
      ...validDoc,
      drawings: [{
        ...validDoc.drawings[0]!,
        effects: { format3d: { extrusionColorRgb: 'xyz' } },
      }],
    };
    expect(() => validateWorkbook(badColor)).toThrow(/extrusionColorRgb/i);
  });

  it('round-trips format3d losslessly through .exlt v1 native package', async () => {
    let counter = 0;
    const makeId = () => `00000000-0000-4000-8000-${String(++counter).padStart(12, '0')}`;
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const format3d = {
      topBevel: { preset: 'circle' as const, widthPt: 6, heightPt: 3 },
      bottomBevel: { preset: 'art-deco' as const, widthPt: 4, heightPt: 2 },
      extrusionH: 18,
      extrusionColorRgb: '335577',
      contourW: 1.5,
      contourColorRgb: '112233',
      material: 'softmetal' as const,
      lightRig: 'contrasting' as const,
      lightDir: 'tr' as const,
      lightAngle: 45,
      rotX: 20,
      rotY: 35,
      rotZ: 10,
      fov: 50,
      distanceFromGroundPt: 8,
      cameraPreset: 'persp-right',
    };
    const doc = {
      ...base,
      drawings: [{
        kind: 'shape' as const,
        id: makeId(),
        name: 'Box 3D',
        preset: 'roundRect' as const,
        placement: { sheetId, row: 1, column: 1, offsetX: 10, offsetY: 10, width: 140, height: 90 },
        fill: { kind: 'solid' as const, colorRgb: '4472C4' },
        effects: {
          bevel: 'circle',
          rotation3d: 'persp-right',
          format3d,
        },
      }],
    };

    const blob = await saveNativePackage(doc);
    const restored = await loadNativePackage(blob);
    expect(restored.drawings).toHaveLength(1);
    expect(restored.drawings![0]!.effects?.format3d).toEqual(format3d);
  });
});

describe('drawing-3d mesh extrusion & camera', () => {
  it('parses SVG paths and triangulates convex and concave polygons', () => {
    const rectPolys = svgPathToPolygons('M 0 0 L 100 0 L 100 60 L 0 60 Z');
    expect(rectPolys).toHaveLength(1);
    expect(rectPolys[0]).toHaveLength(4);
    expect(triangulatePolygon(rectPolys[0]!)).toHaveLength(6);

    const arrow = buildShapeSvgPaths('rightArrow', 120, 80);
    const arrowPolys = arrow.paths.flatMap(p => svgPathToPolygons(p.d));
    expect(arrowPolys.length).toBeGreaterThanOrEqual(1);
    const tris = triangulatePolygon(arrowPolys[0]!);
    expect(tris.length).toBeGreaterThanOrEqual(9);
  });

  it('builds extruded 3D meshes with bevels, side walls, contour, and camera matrices', () => {
    const rect = svgPathToPolygons('M 0 0 L 120 0 L 120 80 L 0 80 Z');
    const resolved = resolveEffective3d({
      format3d: {
        topBevel: { preset: 'circle', widthPt: 6, heightPt: 3 },
        bottomBevel: { preset: 'angle', widthPt: 4, heightPt: 2 },
        extrusionH: 24,
        contourW: 2,
        rotX: 25,
        rotY: 30,
        fov: 45,
      },
    });
    const mesh = buildExtruded3dMesh(rect, 120, 80, resolved);
    expect(mesh.positions.length).toBeGreaterThan(0);
    expect(mesh.positions.length).toBe(mesh.normals.length);
    expect(mesh.indices.length % 3).toBe(0);
    expect(mesh.boundingRadius).toBeGreaterThan(40);

    const groups = new Set(mesh.faceGroups);
    expect(groups.has(0)).toBe(true); // front cap
    expect(groups.has(1)).toBe(true); // bevel
    expect(groups.has(2)).toBe(true); // extrusion wall
    expect(groups.has(3)).toBe(true); // back cap
    expect(groups.has(4)).toBe(true); // contour rim

    const pad = compute3dRenderPadding(120, 80, resolved);
    expect(pad).toBeGreaterThan(24);

    const persp = buildCameraMatrices(120 + pad * 2, 80 + pad * 2, resolved, mesh.boundingRadius);
    expect(persp.modelView).toHaveLength(16);
    expect(persp.projection).toHaveLength(16);
    expect(persp.normalMatrix).toHaveLength(9);
    // Perspective matrix has [11] = -1
    expect(persp.projection[11]).toBe(-1);

    const ortho = buildCameraMatrices(120 + pad * 2, 80 + pad * 2, { ...resolved, fov: 0 }, mesh.boundingRadius);
    // Orthographic matrix has [11] = 0, [15] = 1
    expect(ortho.projection[11]).toBe(0);
    expect(ortho.projection[15]).toBe(1);
  });
});
