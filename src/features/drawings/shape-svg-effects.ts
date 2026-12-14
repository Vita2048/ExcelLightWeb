import type { DrawingLineSketch, PictureEffects } from '../../core/drawing';

export interface ShapeBevelSvgSpec {
  readonly stdDeviation: number;
  readonly surfaceScale: number;
  readonly specularConstant: number;
  readonly specularExponent: number;
  readonly azimuth: number;
  readonly elevation: number;
  readonly inset?: boolean;
}

export interface ShapeSketchSpec {
  readonly baseFrequency: number;
  readonly scale: number;
  readonly numOctaves: number;
}

export interface ShapeSvgFilterSpec {
  readonly active: boolean;
  readonly bevel?: ShapeBevelSvgSpec;
  readonly outerShadow?: {
    readonly dx: number;
    readonly dy: number;
    readonly stdDeviation: number;
    readonly opacity: number;
  };
  readonly innerShadow?: {
    readonly dx: number;
    readonly dy: number;
    readonly stdDeviation: number;
    readonly opacity: number;
  };
  readonly glow?: {
    readonly colorRgb: string;
    readonly stdDeviation: number;
  };
  readonly softEdgeBlur?: number;
  readonly sketch?: ShapeSketchSpec;
}

export function resolveSketchSpec(sketch: DrawingLineSketch | undefined): ShapeSketchSpec | undefined {
  switch (sketch) {
    case 'curved':
      return { baseFrequency: 0.015, scale: 3.5, numOctaves: 1 };
    case 'freehand':
      return { baseFrequency: 0.045, scale: 3.0, numOctaves: 2 };
    case 'scribble':
      return { baseFrequency: 0.085, scale: 4.5, numOctaves: 2 };
    default:
      return undefined;
  }
}

function resolveBevelSpec(bevelId: string): ShapeBevelSvgSpec | undefined {
  switch (bevelId) {
    case 'none':
      return undefined;
    case 'circle':
      return { stdDeviation: 4, surfaceScale: 5, specularConstant: 0.9, specularExponent: 22, azimuth: 225, elevation: 42 };
    case 'relaxed-inset':
      return { stdDeviation: 3, surfaceScale: 3.5, specularConstant: 0.7, specularExponent: 16, azimuth: 45, elevation: 38, inset: true };
    case 'cross':
      return { stdDeviation: 2.5, surfaceScale: 5, specularConstant: 1.0, specularExponent: 26, azimuth: 225, elevation: 36 };
    case 'cool-slant':
      return { stdDeviation: 3.5, surfaceScale: 5.5, specularConstant: 0.95, specularExponent: 20, azimuth: 205, elevation: 34 };
    case 'angle':
      return { stdDeviation: 2, surfaceScale: 4.5, specularConstant: 0.85, specularExponent: 24, azimuth: 225, elevation: 35 };
    case 'soft-round':
      return { stdDeviation: 5.5, surfaceScale: 4.5, specularConstant: 0.75, specularExponent: 16, azimuth: 225, elevation: 48 };
    case 'convex':
      return { stdDeviation: 5, surfaceScale: 5, specularConstant: 0.85, specularExponent: 18, azimuth: 245, elevation: 46 };
    case 'slope':
      return { stdDeviation: 6, surfaceScale: 5.5, specularConstant: 0.8, specularExponent: 14, azimuth: 225, elevation: 40 };
    case 'divot':
      return { stdDeviation: 3.5, surfaceScale: 4, specularConstant: 0.75, specularExponent: 18, azimuth: 45, elevation: 40, inset: true };
    case 'riblet':
      return { stdDeviation: 2.2, surfaceScale: 4.2, specularConstant: 0.9, specularExponent: 24, azimuth: 225, elevation: 38 };
    case 'hard-edge':
      return { stdDeviation: 1.6, surfaceScale: 6, specularConstant: 1.05, specularExponent: 28, azimuth: 225, elevation: 34 };
    case 'art-deco':
      return { stdDeviation: 2.4, surfaceScale: 4.8, specularConstant: 0.95, specularExponent: 24, azimuth: 225, elevation: 36 };
    default:
      return { stdDeviation: 4, surfaceScale: 4.5, specularConstant: 0.85, specularExponent: 20, azimuth: 225, elevation: 42 };
  }
}

function resolveOuterShadow(shadowId: string): ShapeSvgFilterSpec['outerShadow'] {
  switch (shadowId) {
    case 'outer-br': return { dx: 4, dy: 4, stdDeviation: 4, opacity: 0.52 };
    case 'outer-b': return { dx: 0, dy: 5, stdDeviation: 4, opacity: 0.52 };
    case 'outer-bl': return { dx: -4, dy: 4, stdDeviation: 4, opacity: 0.52 };
    case 'outer-r': return { dx: 5, dy: 0, stdDeviation: 4, opacity: 0.48 };
    case 'outer-c': return { dx: 0, dy: 0, stdDeviation: 6, opacity: 0.6 };
    case 'outer-l': return { dx: -5, dy: 0, stdDeviation: 4, opacity: 0.48 };
    case 'outer-tr': return { dx: 4, dy: -4, stdDeviation: 4, opacity: 0.48 };
    case 'outer-t': return { dx: 0, dy: -5, stdDeviation: 4, opacity: 0.48 };
    case 'outer-tl': return { dx: -4, dy: -4, stdDeviation: 4, opacity: 0.48 };
    case 'persp-ul': return { dx: -7, dy: -5, stdDeviation: 5, opacity: 0.44 };
    case 'persp-ur': return { dx: 7, dy: -5, stdDeviation: 5, opacity: 0.44 };
    case 'persp-below': return { dx: 0, dy: 11, stdDeviation: 5, opacity: 0.5 };
    case 'persp-ll': return { dx: -7, dy: 8, stdDeviation: 5, opacity: 0.48 };
    case 'persp-lr': return { dx: 7, dy: 8, stdDeviation: 5, opacity: 0.48 };
    default: return undefined;
  }
}

function resolveInnerShadow(shadowId: string): ShapeSvgFilterSpec['innerShadow'] {
  switch (shadowId) {
    case 'inner-tl': return { dx: 4, dy: 4, stdDeviation: 4, opacity: 0.62 };
    case 'inner-t': return { dx: 0, dy: 5, stdDeviation: 4, opacity: 0.62 };
    case 'inner-tr': return { dx: -4, dy: 4, stdDeviation: 4, opacity: 0.62 };
    case 'inner-l': return { dx: 5, dy: 0, stdDeviation: 4, opacity: 0.62 };
    case 'inner-c': return { dx: 0, dy: 0, stdDeviation: 6, opacity: 0.68 };
    case 'inner-r': return { dx: -5, dy: 0, stdDeviation: 4, opacity: 0.62 };
    case 'inner-bl': return { dx: 4, dy: -4, stdDeviation: 4, opacity: 0.62 };
    case 'inner-b': return { dx: 0, dy: -5, stdDeviation: 4, opacity: 0.62 };
    case 'inner-br': return { dx: -4, dy: -4, stdDeviation: 4, opacity: 0.62 };
    default: return undefined;
  }
}

export function getShapeSvgFilterSpec(
  effects: PictureEffects | undefined,
  sketch?: DrawingLineSketch,
): ShapeSvgFilterSpec {
  const bevel = effects?.bevel ? resolveBevelSpec(effects.bevel) : undefined;
  const outerShadow = effects?.shadow ? resolveOuterShadow(effects.shadow) : undefined;
  const innerShadow = effects?.shadow ? resolveInnerShadow(effects.shadow) : undefined;
  const glow = effects?.glow && effects.glow.size > 0
    ? { colorRgb: effects.glow.colorRgb, stdDeviation: Math.max(2, effects.glow.size * 0.7) }
    : undefined;
  const softEdgeBlur = effects?.softEdges && effects.softEdges > 0
    ? Math.min(18, effects.softEdges * 0.55)
    : undefined;
  const sketchSpec = resolveSketchSpec(sketch);

  const active = Boolean(bevel || outerShadow || innerShadow || glow || softEdgeBlur || sketchSpec);
  return {
    active,
    ...(bevel && { bevel }),
    ...(outerShadow && { outerShadow }),
    ...(innerShadow && { innerShadow }),
    ...(glow && { glow }),
    ...(softEdgeBlur !== undefined && { softEdgeBlur }),
    ...(sketchSpec && { sketch: sketchSpec }),
  };
}
