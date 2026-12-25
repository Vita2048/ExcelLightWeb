export const drawing3dLimits = Object.freeze({
  maxBevelPt: 1584,
  maxExtrusionPt: 1584,
  maxContourPt: 1584,
  maxDistancePt: 1584,
  minFovDeg: 0,
  maxFovDeg: 120,
});

export const drawing3dBevelPresets = [
  'circle',
  'relaxed-inset',
  'cross',
  'cool-slant',
  'angle',
  'soft-round',
  'convex',
  'slope',
  'divot',
  'riblet',
  'hard-edge',
  'art-deco',
] as const;

export type Drawing3dBevelPreset = (typeof drawing3dBevelPresets)[number];

export interface Drawing3dBevel {
  readonly preset: Drawing3dBevelPreset;
  readonly widthPt: number;
  readonly heightPt: number;
}

export const drawing3dMaterials = [
  'matte',
  'warmMatte',
  'plastic',
  'metal',
  'dkEdge',
  'softEdge',
  'flat',
  'softmetal',
  'clear',
  'powder',
  'translucentPowder',
] as const;

export type Drawing3dMaterial = (typeof drawing3dMaterials)[number];

export interface Drawing3dMaterialSpec {
  readonly id: Drawing3dMaterial;
  readonly label: string;
  readonly ambient: number;
  readonly diffuse: number;
  readonly specular: number;
  readonly shininess: number;
  readonly metallic: number;
  readonly opacity: number;
  readonly rimBoost: number;
  readonly flatShaded: boolean;
}

export const drawing3dMaterialSpecs: Readonly<Record<Drawing3dMaterial, Drawing3dMaterialSpec>> = Object.freeze({
  matte: {
    id: 'matte',
    label: 'Matte',
    ambient: 0.42,
    diffuse: 0.72,
    specular: 0.08,
    shininess: 8,
    metallic: 0.0,
    opacity: 1.0,
    rimBoost: 0.0,
    flatShaded: false,
  },
  warmMatte: {
    id: 'warmMatte',
    label: 'Warm Matte',
    ambient: 0.46,
    diffuse: 0.74,
    specular: 0.14,
    shininess: 14,
    metallic: 0.04,
    opacity: 1.0,
    rimBoost: 0.06,
    flatShaded: false,
  },
  plastic: {
    id: 'plastic',
    label: 'Plastic',
    ambient: 0.32,
    diffuse: 0.76,
    specular: 0.58,
    shininess: 48,
    metallic: 0.05,
    opacity: 1.0,
    rimBoost: 0.12,
    flatShaded: false,
  },
  metal: {
    id: 'metal',
    label: 'Metal',
    ambient: 0.24,
    diffuse: 0.48,
    specular: 0.95,
    shininess: 96,
    metallic: 0.88,
    opacity: 1.0,
    rimBoost: 0.26,
    flatShaded: false,
  },
  dkEdge: {
    id: 'dkEdge',
    label: 'Dark Edge',
    ambient: 0.28,
    diffuse: 0.65,
    specular: 0.32,
    shininess: 26,
    metallic: 0.2,
    opacity: 1.0,
    rimBoost: -0.25,
    flatShaded: false,
  },
  softEdge: {
    id: 'softEdge',
    label: 'Soft Edge',
    ambient: 0.5,
    diffuse: 0.66,
    specular: 0.16,
    shininess: 12,
    metallic: 0.0,
    opacity: 1.0,
    rimBoost: 0.22,
    flatShaded: false,
  },
  flat: {
    id: 'flat',
    label: 'Flat',
    ambient: 0.88,
    diffuse: 0.18,
    specular: 0.0,
    shininess: 4,
    metallic: 0.0,
    opacity: 1.0,
    rimBoost: 0.0,
    flatShaded: true,
  },
  softmetal: {
    id: 'softmetal',
    label: 'Soft Metal',
    ambient: 0.3,
    diffuse: 0.56,
    specular: 0.78,
    shininess: 56,
    metallic: 0.68,
    opacity: 1.0,
    rimBoost: 0.2,
    flatShaded: false,
  },
  clear: {
    id: 'clear',
    label: 'Clear',
    ambient: 0.34,
    diffuse: 0.5,
    specular: 0.9,
    shininess: 112,
    metallic: 0.18,
    opacity: 0.62,
    rimBoost: 0.34,
    flatShaded: false,
  },
  powder: {
    id: 'powder',
    label: 'Powder',
    ambient: 0.52,
    diffuse: 0.68,
    specular: 0.05,
    shininess: 6,
    metallic: 0.0,
    opacity: 1.0,
    rimBoost: 0.1,
    flatShaded: false,
  },
  translucentPowder: {
    id: 'translucentPowder',
    label: 'Translucent Powder',
    ambient: 0.52,
    diffuse: 0.62,
    specular: 0.12,
    shininess: 10,
    metallic: 0.0,
    opacity: 0.78,
    rimBoost: 0.18,
    flatShaded: false,
  },
});

export const drawing3dLightRigs = [
  'threePt',
  'balanced',
  'soft',
  'harsh',
  'flood',
  'contrasting',
  'morning',
  'sunrise',
  'sunset',
  'chilly',
  'freezing',
  'flat',
  'twoPt',
  'glow',
  'brightRoom',
  'legacyFlat1',
  'legacyNormal1',
] as const;

export type Drawing3dLightRig = (typeof drawing3dLightRigs)[number];

export const drawing3dLightDirections = [
  'tl',
  't',
  'tr',
  'l',
  'r',
  'bl',
  'b',
  'br',
] as const;

export type Drawing3dLightDirection = (typeof drawing3dLightDirections)[number];

export interface Drawing3dDirectionalLight {
  readonly dir: readonly [number, number, number];
  readonly color: readonly [number, number, number];
  readonly intensity: number;
}

export interface Drawing3dLightRigSpec {
  readonly id: Drawing3dLightRig;
  readonly label: string;
  readonly ambient: readonly [number, number, number];
  readonly lights: readonly Drawing3dDirectionalLight[];
}

export const drawing3dLightRigSpecs: Readonly<Record<Drawing3dLightRig, Drawing3dLightRigSpec>> = Object.freeze({
  threePt: {
    id: 'threePt',
    label: 'Three Point',
    ambient: [0.42, 0.42, 0.44],
    lights: [
      { dir: [-0.28, 0.48, 0.84], color: [1.0, 0.99, 0.96], intensity: 0.92 },
      { dir: [0.55, 0.22, 0.8], color: [0.88, 0.92, 1.0], intensity: 0.58 },
      { dir: [0.0, -0.5, -0.75], color: [0.9, 0.94, 1.0], intensity: 0.38 },
    ],
  },
  balanced: {
    id: 'balanced',
    label: 'Balanced',
    ambient: [0.38, 0.38, 0.38],
    lights: [
      { dir: [-0.4, 0.5, 0.75], color: [1.0, 1.0, 1.0], intensity: 0.75 },
      { dir: [0.5, -0.3, 0.65], color: [0.95, 0.96, 1.0], intensity: 0.5 },
    ],
  },
  soft: {
    id: 'soft',
    label: 'Soft',
    ambient: [0.52, 0.52, 0.54],
    lights: [
      { dir: [-0.3, 0.55, 0.78], color: [1.0, 0.99, 0.98], intensity: 0.55 },
      { dir: [0.45, 0.2, 0.7], color: [0.94, 0.96, 1.0], intensity: 0.32 },
    ],
  },
  harsh: {
    id: 'harsh',
    label: 'Harsh',
    ambient: [0.16, 0.16, 0.18],
    lights: [
      { dir: [-0.65, 0.75, 0.55], color: [1.0, 1.0, 0.98], intensity: 1.35 },
      { dir: [0.6, -0.4, -0.35], color: [0.75, 0.8, 0.9], intensity: 0.22 },
    ],
  },
  flood: {
    id: 'flood',
    label: 'Flood',
    ambient: [0.62, 0.62, 0.64],
    lights: [
      { dir: [0.0, 0.25, 0.95], color: [1.0, 1.0, 1.0], intensity: 0.7 },
    ],
  },
  contrasting: {
    id: 'contrasting',
    label: 'Contrasting',
    ambient: [0.22, 0.22, 0.24],
    lights: [
      { dir: [-0.55, 0.7, 0.6], color: [1.0, 0.98, 0.95], intensity: 1.15 },
      { dir: [0.75, -0.45, 0.25], color: [0.7, 0.82, 1.0], intensity: 0.5 },
    ],
  },
  morning: {
    id: 'morning',
    label: 'Morning',
    ambient: [0.34, 0.38, 0.44],
    lights: [
      { dir: [-0.7, 0.45, 0.6], color: [0.9, 0.95, 1.0], intensity: 0.92 },
      { dir: [0.6, 0.3, 0.4], color: [1.0, 0.92, 0.82], intensity: 0.38 },
    ],
  },
  sunrise: {
    id: 'sunrise',
    label: 'Sunrise',
    ambient: [0.36, 0.29, 0.26],
    lights: [
      { dir: [-0.8, 0.3, 0.5], color: [1.0, 0.78, 0.58], intensity: 1.05 },
      { dir: [0.5, 0.5, 0.6], color: [0.85, 0.88, 1.0], intensity: 0.32 },
    ],
  },
  sunset: {
    id: 'sunset',
    label: 'Sunset',
    ambient: [0.34, 0.26, 0.28],
    lights: [
      { dir: [0.8, 0.32, 0.52], color: [1.0, 0.68, 0.48], intensity: 1.08 },
      { dir: [-0.5, 0.5, 0.55], color: [0.72, 0.74, 0.98], intensity: 0.36 },
    ],
  },
  chilly: {
    id: 'chilly',
    label: 'Chilly',
    ambient: [0.28, 0.34, 0.44],
    lights: [
      { dir: [-0.45, 0.65, 0.65], color: [0.8, 0.92, 1.0], intensity: 0.92 },
      { dir: [0.6, -0.2, 0.5], color: [0.68, 0.82, 1.0], intensity: 0.42 },
    ],
  },
  freezing: {
    id: 'freezing',
    label: 'Freezing',
    ambient: [0.24, 0.34, 0.48],
    lights: [
      { dir: [0.0, 0.72, 0.7], color: [0.7, 0.88, 1.0], intensity: 1.0 },
      { dir: [-0.65, -0.2, 0.45], color: [0.62, 0.8, 1.0], intensity: 0.48 },
    ],
  },
  flat: {
    id: 'flat',
    label: 'Flat',
    ambient: [0.82, 0.82, 0.82],
    lights: [
      { dir: [0.0, 0.1, 0.99], color: [1.0, 1.0, 1.0], intensity: 0.28 },
    ],
  },
  twoPt: {
    id: 'twoPt',
    label: 'Two Point',
    ambient: [0.3, 0.3, 0.32],
    lights: [
      { dir: [-0.55, 0.55, 0.65], color: [1.0, 0.99, 0.96], intensity: 0.92 },
      { dir: [0.65, -0.35, 0.55], color: [0.86, 0.9, 1.0], intensity: 0.46 },
    ],
  },
  glow: {
    id: 'glow',
    label: 'Glow',
    ambient: [0.46, 0.46, 0.5],
    lights: [
      { dir: [0.0, 0.35, 0.9], color: [1.0, 0.98, 0.94], intensity: 0.75 },
      { dir: [0.0, -0.7, 0.45], color: [0.9, 0.95, 1.0], intensity: 0.42 },
    ],
  },
  brightRoom: {
    id: 'brightRoom',
    label: 'Bright Room',
    ambient: [0.58, 0.58, 0.6],
    lights: [
      { dir: [-0.35, 0.65, 0.68], color: [1.0, 1.0, 1.0], intensity: 0.78 },
      { dir: [0.55, 0.3, 0.65], color: [0.96, 0.98, 1.0], intensity: 0.48 },
    ],
  },
  legacyFlat1: {
    id: 'legacyFlat1',
    label: 'Legacy Flat',
    ambient: [0.76, 0.76, 0.76],
    lights: [
      { dir: [-0.2, 0.3, 0.93], color: [1.0, 1.0, 1.0], intensity: 0.34 },
    ],
  },
  legacyNormal1: {
    id: 'legacyNormal1',
    label: 'Legacy Normal',
    ambient: [0.35, 0.35, 0.36],
    lights: [
      { dir: [-0.4, 0.55, 0.72], color: [1.0, 1.0, 1.0], intensity: 0.85 },
      { dir: [0.55, -0.25, 0.5], color: [0.9, 0.92, 0.96], intensity: 0.35 },
    ],
  },
});

export interface Drawing3dEffects {
  readonly topBevel?: Drawing3dBevel;
  readonly bottomBevel?: Drawing3dBevel;
  readonly extrusionH?: number;
  readonly extrusionColorRgb?: string;
  readonly contourW?: number;
  readonly contourColorRgb?: string;
  readonly material?: Drawing3dMaterial;
  readonly lightRig?: Drawing3dLightRig;
  readonly lightDir?: Drawing3dLightDirection;
  readonly lightAngle?: number;
  readonly rotX?: number;
  readonly rotY?: number;
  readonly rotZ?: number;
  readonly fov?: number;
  readonly distanceFromGroundPt?: number;
  readonly cameraPreset?: string;
}

export interface Rotation3dPresetParams {
  readonly rotX: number;
  readonly rotY: number;
  readonly rotZ: number;
  readonly fov: number;
}

export const rotation3dPresetParams: Readonly<Record<string, Rotation3dPresetParams>> = Object.freeze({
  'iso-left-down': { rotX: 35.3, rotY: 315, rotZ: 0, fov: 0 },
  'iso-right-up': { rotX: 324.7, rotY: 45, rotZ: 0, fov: 0 },
  'iso-top-up': { rotX: 35.3, rotY: 45, rotZ: 315, fov: 0 },
  'iso-bottom-down': { rotX: 324.7, rotY: 315, rotZ: 45, fov: 0 },
  'off-axis-1-left': { rotX: 18, rotY: 342, rotZ: 0, fov: 0 },
  'off-axis-1-right': { rotX: 18, rotY: 18, rotZ: 0, fov: 0 },
  'off-axis-1-top': { rotX: 30, rotY: 0, rotZ: 0, fov: 0 },
  'off-axis-2-left': { rotX: 18, rotY: 335, rotZ: 348, fov: 0 },
  'off-axis-2-right': { rotX: 12, rotY: 32, rotZ: 0, fov: 0 },
  'off-axis-2-top': { rotX: 28, rotY: 346, rotZ: 0, fov: 0 },
  'persp-front': { rotX: 15, rotY: 0, rotZ: 0, fov: 45 },
  'persp-left': { rotX: 0, rotY: 335, rotZ: 0, fov: 45 },
  'persp-right': { rotX: 0, rotY: 25, rotZ: 0, fov: 45 },
  'persp-above': { rotX: 28, rotY: 0, rotZ: 0, fov: 45 },
  'persp-below': { rotX: 332, rotY: 0, rotZ: 0, fov: 45 },
  'persp-heroic-l': { rotX: 14, rotY: 322, rotZ: 0, fov: 65 },
  'persp-heroic-r': { rotX: 14, rotY: 38, rotZ: 0, fov: 65 },
  'persp-relaxed': { rotX: 22, rotY: 348, rotZ: 0, fov: 45 },
  'persp-moderately-l': { rotX: 10, rotY: 338, rotZ: 354, fov: 45 },
  'persp-moderately-r': { rotX: 10, rotY: 22, rotZ: 6, fov: 45 },
  'persp-contrasting': { rotX: 344, rotY: 328, rotZ: 0, fov: 55 },
  'oblique-tr': { rotX: 348, rotY: 16, rotZ: 0, fov: 0 },
  'oblique-tl': { rotX: 348, rotY: 344, rotZ: 0, fov: 0 },
  'oblique-br': { rotX: 12, rotY: 16, rotZ: 0, fov: 0 },
  'oblique-bl': { rotX: 12, rotY: 344, rotZ: 0, fov: 0 },
});

export function isValidDrawing3dBevelPreset(value: unknown): value is Drawing3dBevelPreset {
  return typeof value === 'string' && (drawing3dBevelPresets as readonly string[]).includes(value);
}

export function isValidDrawing3dMaterial(value: unknown): value is Drawing3dMaterial {
  return typeof value === 'string' && (drawing3dMaterials as readonly string[]).includes(value);
}

export function isValidDrawing3dLightRig(value: unknown): value is Drawing3dLightRig {
  return typeof value === 'string' && (drawing3dLightRigs as readonly string[]).includes(value);
}

export function isValidDrawing3dLightDirection(value: unknown): value is Drawing3dLightDirection {
  return typeof value === 'string' && (drawing3dLightDirections as readonly string[]).includes(value);
}

export const bevelPresetToOoxml: Readonly<Record<Drawing3dBevelPreset, string>> = Object.freeze({
  circle: 'circle',
  'relaxed-inset': 'relaxedInset',
  cross: 'cross',
  'cool-slant': 'coolSlant',
  angle: 'angle',
  'soft-round': 'softRound',
  convex: 'convex',
  slope: 'slope',
  divot: 'divot',
  riblet: 'riblet',
  'hard-edge': 'hardEdge',
  'art-deco': 'artDeco',
});

export const ooxmlToBevelPreset: Readonly<Record<string, Drawing3dBevelPreset>> = Object.freeze({
  circle: 'circle',
  relaxedinset: 'relaxed-inset',
  cross: 'cross',
  coolslant: 'cool-slant',
  angle: 'angle',
  softround: 'soft-round',
  convex: 'convex',
  slope: 'slope',
  divot: 'divot',
  riblet: 'riblet',
  hardedge: 'hard-edge',
  artdeco: 'art-deco',
});

export const materialToOoxml: Readonly<Record<Drawing3dMaterial, string>> = Object.freeze({
  matte: 'matte',
  warmMatte: 'warmMatte',
  plastic: 'plastic',
  metal: 'metal',
  dkEdge: 'dkEdge',
  softEdge: 'softEdge',
  flat: 'flat',
  softmetal: 'softmetal',
  clear: 'clear',
  powder: 'powder',
  translucentPowder: 'translucentPowder',
});

export const ooxmlToMaterial: Readonly<Record<string, Drawing3dMaterial>> = Object.freeze({
  matte: 'matte',
  warmmatte: 'warmMatte',
  plastic: 'plastic',
  metal: 'metal',
  dkedge: 'dkEdge',
  softedge: 'softEdge',
  flat: 'flat',
  softmetal: 'softmetal',
  clear: 'clear',
  powder: 'powder',
  translucentpowder: 'translucentPowder',
  // Legacy aliases
  legacymatte: 'matte',
  legacyplastic: 'plastic',
  legacymetal: 'metal',
  legacywireframe: 'flat',
});

export const lightRigToOoxml: Readonly<Record<Drawing3dLightRig, string>> = Object.freeze({
  threePt: 'threePt',
  balanced: 'balanced',
  soft: 'soft',
  harsh: 'harsh',
  flood: 'flood',
  contrasting: 'contrasting',
  morning: 'morning',
  sunrise: 'sunrise',
  sunset: 'sunset',
  chilly: 'chilly',
  freezing: 'freezing',
  flat: 'flat',
  twoPt: 'twoPt',
  glow: 'glow',
  brightRoom: 'brightRoom',
  legacyFlat1: 'legacyFlat1',
  legacyNormal1: 'legacyNormal1',
});

export const ooxmlToLightRig: Readonly<Record<string, Drawing3dLightRig>> = Object.freeze({
  threept: 'threePt',
  balanced: 'balanced',
  soft: 'soft',
  harsh: 'harsh',
  flood: 'flood',
  contrasting: 'contrasting',
  morning: 'morning',
  sunrise: 'sunrise',
  sunset: 'sunset',
  chilly: 'chilly',
  freezing: 'freezing',
  flat: 'flat',
  twopt: 'twoPt',
  glow: 'glow',
  brightroom: 'brightRoom',
  legacyflat1: 'legacyFlat1',
  legacyflat2: 'legacyFlat1',
  legacyflat3: 'legacyFlat1',
  legacyflat4: 'legacyFlat1',
  legacynormal1: 'legacyNormal1',
  legacynormal2: 'legacyNormal1',
  legacynormal3: 'legacyNormal1',
  legacynormal4: 'legacyNormal1',
  legacyharsh1: 'harsh',
  legacyharsh2: 'harsh',
  legacyharsh3: 'harsh',
  legacyharsh4: 'harsh',
});

export function normalizeDrawing3dBevel(bevel: Drawing3dBevel | undefined): Drawing3dBevel | undefined {
  if (!bevel) return undefined;
  const widthPt = Math.max(0, Math.min(drawing3dLimits.maxBevelPt, Math.round(bevel.widthPt * 100) / 100));
  const heightPt = Math.max(0, Math.min(drawing3dLimits.maxBevelPt, Math.round(bevel.heightPt * 100) / 100));
  if (!Number.isFinite(widthPt) || !Number.isFinite(heightPt)) return undefined;
  if (widthPt === 0 && heightPt === 0) return undefined;
  return {
    preset: isValidDrawing3dBevelPreset(bevel.preset) ? bevel.preset : 'circle',
    widthPt,
    heightPt,
  };
}

function normalizeAngleDeg(value: number | undefined): number | undefined {
  if (value === undefined || !Number.isFinite(value)) return undefined;
  const wrapped = ((value % 360) + 360) % 360;
  const rounded = Math.round(wrapped * 100) / 100;
  return rounded === 360 ? 0 : rounded;
}

export function normalizeDrawing3dEffects(raw: Drawing3dEffects | undefined): Drawing3dEffects | undefined {
  if (!raw) return undefined;
  const topBevel = normalizeDrawing3dBevel(raw.topBevel);
  const bottomBevel = normalizeDrawing3dBevel(raw.bottomBevel);
  const extrusionH = raw.extrusionH !== undefined && Number.isFinite(raw.extrusionH) && raw.extrusionH > 0
    ? Math.min(drawing3dLimits.maxExtrusionPt, Math.round(raw.extrusionH * 100) / 100)
    : undefined;
  const extrusionColorRgb = raw.extrusionColorRgb && /^[0-9A-Fa-f]{6}$/u.test(raw.extrusionColorRgb)
    ? raw.extrusionColorRgb.toUpperCase()
    : undefined;
  const contourW = raw.contourW !== undefined && Number.isFinite(raw.contourW) && raw.contourW > 0
    ? Math.min(drawing3dLimits.maxContourPt, Math.round(raw.contourW * 100) / 100)
    : undefined;
  const contourColorRgb = raw.contourColorRgb && /^[0-9A-Fa-f]{6}$/u.test(raw.contourColorRgb)
    ? raw.contourColorRgb.toUpperCase()
    : undefined;
  const material = isValidDrawing3dMaterial(raw.material) ? raw.material : undefined;
  const lightRig = isValidDrawing3dLightRig(raw.lightRig) ? raw.lightRig : undefined;
  const lightDir = isValidDrawing3dLightDirection(raw.lightDir) ? raw.lightDir : undefined;
  const lightAngle = normalizeAngleDeg(raw.lightAngle);
  const rotX = normalizeAngleDeg(raw.rotX);
  const rotY = normalizeAngleDeg(raw.rotY);
  const rotZ = normalizeAngleDeg(raw.rotZ);
  const fov = raw.fov !== undefined && Number.isFinite(raw.fov) && raw.fov > 0
    ? Math.min(drawing3dLimits.maxFovDeg, Math.round(raw.fov * 100) / 100)
    : undefined;
  const distanceFromGroundPt = raw.distanceFromGroundPt !== undefined && Number.isFinite(raw.distanceFromGroundPt) && raw.distanceFromGroundPt !== 0
    ? Math.max(-drawing3dLimits.maxDistancePt, Math.min(drawing3dLimits.maxDistancePt, Math.round(raw.distanceFromGroundPt * 100) / 100))
    : undefined;
  const cameraPreset = typeof raw.cameraPreset === 'string' && raw.cameraPreset.trim().length > 0 && raw.cameraPreset.trim().length <= 64
    ? raw.cameraPreset.trim()
    : undefined;

  const cleaned: Drawing3dEffects = {
    ...(topBevel !== undefined ? { topBevel } : {}),
    ...(bottomBevel !== undefined ? { bottomBevel } : {}),
    ...(extrusionH !== undefined ? { extrusionH } : {}),
    ...(extrusionColorRgb !== undefined ? { extrusionColorRgb } : {}),
    ...(contourW !== undefined ? { contourW } : {}),
    ...(contourColorRgb !== undefined ? { contourColorRgb } : {}),
    ...(material !== undefined ? { material } : {}),
    ...(lightRig !== undefined ? { lightRig } : {}),
    ...(lightDir !== undefined ? { lightDir } : {}),
    ...(lightAngle !== undefined && lightAngle !== 0 ? { lightAngle } : {}),
    ...(rotX !== undefined && rotX !== 0 ? { rotX } : {}),
    ...(rotY !== undefined && rotY !== 0 ? { rotY } : {}),
    ...(rotZ !== undefined && rotZ !== 0 ? { rotZ } : {}),
    ...(fov !== undefined && fov > 0 ? { fov } : {}),
    ...(distanceFromGroundPt !== undefined && distanceFromGroundPt !== 0 ? { distanceFromGroundPt } : {}),
    ...(cameraPreset !== undefined ? { cameraPreset } : {}),
  };

  return Object.keys(cleaned).length > 0 ? cleaned : undefined;
}

export function hasTrue3dEffects(
  effects: {
    readonly bevel?: string | undefined;
    readonly rotation3d?: string | undefined;
    readonly format3d?: Drawing3dEffects | undefined;
  } | undefined,
): boolean {
  const f = effects?.format3d;
  if (!f) return false;
  return Boolean(
    (f.extrusionH !== undefined && f.extrusionH > 0) ||
    f.bottomBevel !== undefined ||
    (f.contourW !== undefined && f.contourW > 0) ||
    (f.material !== undefined && f.material !== 'warmMatte') ||
    (f.lightRig !== undefined && f.lightRig !== 'threePt') ||
    (f.lightDir !== undefined && f.lightDir !== 't') ||
    (f.lightAngle !== undefined && f.lightAngle !== 0) ||
    (f.distanceFromGroundPt !== undefined && f.distanceFromGroundPt !== 0),
  );
}

export interface Resolved3dEffects {
  readonly topBevel?: Drawing3dBevel;
  readonly bottomBevel?: Drawing3dBevel;
  readonly extrusionH: number;
  readonly extrusionColorRgb?: string;
  readonly contourW: number;
  readonly contourColorRgb?: string;
  readonly material: Drawing3dMaterial;
  readonly lightRig: Drawing3dLightRig;
  readonly lightDir: Drawing3dLightDirection;
  readonly lightAngle: number;
  readonly rotX: number;
  readonly rotY: number;
  readonly rotZ: number;
  readonly fov: number;
  readonly distanceFromGroundPt: number;
  readonly cameraPreset?: string;
}

export function resolveEffective3d(
  effects: {
    readonly bevel?: string | undefined;
    readonly rotation3d?: string | undefined;
    readonly format3d?: Drawing3dEffects | undefined;
  } | undefined,
): Resolved3dEffects {
  const f = effects?.format3d;
  const rotPreset = (f?.cameraPreset ? rotation3dPresetParams[f.cameraPreset] : undefined)
    ?? (effects?.rotation3d ? rotation3dPresetParams[effects.rotation3d] : undefined);
  const topBevel = f?.topBevel ?? (
    effects?.bevel && effects.bevel !== 'none' && isValidDrawing3dBevelPreset(effects.bevel)
      ? { preset: effects.bevel, widthPt: 6, heightPt: 2 }
      : undefined
  );
  return {
    ...(topBevel !== undefined ? { topBevel } : {}),
    ...(f?.bottomBevel !== undefined ? { bottomBevel: f.bottomBevel } : {}),
    extrusionH: f?.extrusionH ?? 0,
    ...(f?.extrusionColorRgb !== undefined ? { extrusionColorRgb: f.extrusionColorRgb } : {}),
    contourW: f?.contourW ?? 0,
    ...(f?.contourColorRgb !== undefined ? { contourColorRgb: f.contourColorRgb } : {}),
    material: f?.material ?? 'warmMatte',
    lightRig: f?.lightRig ?? 'threePt',
    lightDir: f?.lightDir ?? 't',
    lightAngle: f?.lightAngle ?? 0,
    rotX: f?.rotX ?? rotPreset?.rotX ?? 0,
    rotY: f?.rotY ?? rotPreset?.rotY ?? 0,
    rotZ: f?.rotZ ?? rotPreset?.rotZ ?? 0,
    fov: f?.fov ?? rotPreset?.fov ?? 0,
    distanceFromGroundPt: f?.distanceFromGroundPt ?? 0,
    ...(f?.cameraPreset !== undefined ? { cameraPreset: f.cameraPreset } : {}),
  };
}
