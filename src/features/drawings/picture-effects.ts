import type { CSSProperties } from 'react';
import type { PictureAdjustments, PictureEffects, PictureObject } from '../../core/drawing';

export interface SharpnessPreset {
  readonly value: number;
  readonly label: string;
}

export const sharpenSoftenPresets: readonly SharpnessPreset[] = [
  { value: -50, label: 'Soften: 50%' },
  { value: -25, label: 'Soften: 25%' },
  { value: 0, label: 'Sharpen: 0% (Normal)' },
  { value: 25, label: 'Sharpen: 25%' },
  { value: 50, label: 'Sharpen: 50%' },
];

export const brightnessContrastSteps: readonly number[] = [-40, -20, 0, 20, 40];

export const saturationPresets: readonly { readonly value: number; readonly label: string }[] = [
  { value: 0, label: 'Saturation: 0%' },
  { value: 33, label: 'Saturation: 33%' },
  { value: 66, label: 'Saturation: 66%' },
  { value: 100, label: 'Saturation: 100% (Normal)' },
  { value: 200, label: 'Saturation: 200%' },
  { value: 300, label: 'Saturation: 300%' },
  { value: 400, label: 'Saturation: 400%' },
];

export const temperaturePresets: readonly { readonly value: number; readonly label: string }[] = [
  { value: 4700, label: 'Temperature: 4700 K' },
  { value: 5300, label: 'Temperature: 5300 K' },
  { value: 5900, label: 'Temperature: 5900 K' },
  { value: 6500, label: 'Temperature: 6500 K (Normal)' },
  { value: 7200, label: 'Temperature: 7200 K' },
  { value: 8800, label: 'Temperature: 8800 K' },
  { value: 11200, label: 'Temperature: 11200 K' },
];

export interface RecolorPreset {
  readonly id: string;
  readonly label: string;
  readonly filter: string;
  readonly tintBg?: string;
}

export const recolorPresets: readonly RecolorPreset[] = [
  { id: 'none', label: 'No Recolor', filter: '' },
  { id: 'grayscale', label: 'Grayscale', filter: 'grayscale(100%)' },
  { id: 'sepia', label: 'Sepia', filter: 'sepia(90%)' },
  { id: 'washout', label: 'Washout', filter: 'brightness(138%) contrast(65%) saturate(60%)' },
  { id: 'bw-25', label: 'Black and White: 25%', filter: 'grayscale(100%) contrast(220%) brightness(115%)' },
  { id: 'bw-50', label: 'Black and White: 50%', filter: 'grayscale(100%) contrast(320%)' },
  { id: 'bw-75', label: 'Black and White: 75%', filter: 'grayscale(100%) contrast(220%) brightness(85%)' },
  { id: 'dark-blue', label: 'Blue, Accent color 1 Dark', filter: 'grayscale(100%) sepia(100%) hue-rotate(185deg) saturate(260%) brightness(82%)' },
  { id: 'dark-indigo', label: 'Indigo, Accent color 2 Dark', filter: 'grayscale(100%) sepia(100%) hue-rotate(205deg) saturate(240%) brightness(80%)' },
  { id: 'dark-orange', label: 'Orange, Accent color 3 Dark', filter: 'grayscale(100%) sepia(100%) hue-rotate(-15deg) saturate(280%) brightness(86%)' },
  { id: 'dark-gray', label: 'Gray-50%, Accent color 4 Dark', filter: 'grayscale(100%) brightness(78%)' },
  { id: 'dark-gold', label: 'Gold, Accent color 5 Dark', filter: 'grayscale(100%) sepia(100%) hue-rotate(12deg) saturate(300%) brightness(88%)' },
  { id: 'dark-sky', label: 'Sky Blue, Accent color 6 Dark', filter: 'grayscale(100%) sepia(100%) hue-rotate(165deg) saturate(240%) brightness(88%)' },
  { id: 'dark-green', label: 'Green, Accent color 7 Dark', filter: 'grayscale(100%) sepia(100%) hue-rotate(78deg) saturate(240%) brightness(84%)' },
  { id: 'light-gray', label: 'White, Background 1 Light', filter: 'grayscale(100%) brightness(120%)', tintBg: '#d9d9d9' },
  { id: 'light-blue', label: 'Blue, Accent color 1 Light', filter: 'grayscale(100%) sepia(100%) hue-rotate(185deg) saturate(210%) brightness(115%)', tintBg: '#255e91' },
  { id: 'light-orange', label: 'Orange, Accent color 3 Light', filter: 'grayscale(100%) sepia(100%) hue-rotate(-15deg) saturate(220%) brightness(115%)', tintBg: '#c55a11' },
  { id: 'light-slate', label: 'Gray-50%, Accent color 4 Light', filter: 'grayscale(100%) brightness(112%)', tintBg: '#7f7f7f' },
  { id: 'light-gold', label: 'Gold, Accent color 5 Light', filter: 'grayscale(100%) sepia(100%) hue-rotate(12deg) saturate(220%) brightness(115%)', tintBg: '#bf9000' },
  { id: 'light-sky', label: 'Sky Blue, Accent color 6 Light', filter: 'grayscale(100%) sepia(100%) hue-rotate(165deg) saturate(200%) brightness(115%)', tintBg: '#2f75b5' },
  { id: 'light-green', label: 'Green, Accent color 7 Light', filter: 'grayscale(100%) sepia(100%) hue-rotate(78deg) saturate(200%) brightness(112%)', tintBg: '#548235' },
];

export interface ArtisticEffectPreset {
  readonly id: string;
  readonly label: string;
  readonly filter: string;
}

export const artisticEffectPresets: readonly ArtisticEffectPreset[] = [
  { id: 'none', label: 'None', filter: '' },
  { id: 'marker', label: 'Marker', filter: 'saturate(180%) contrast(135%)' },
  { id: 'pencil-grayscale', label: 'Pencil Grayscale', filter: 'url(#pic-fx-pencil-gray)' },
  { id: 'pencil-sketch', label: 'Pencil Sketch', filter: 'grayscale(100%) contrast(190%) brightness(115%)' },
  { id: 'line-drawing', label: 'Line Drawing', filter: 'grayscale(100%) contrast(260%) brightness(110%)' },
  { id: 'chalk-sketch', label: 'Chalk Sketch', filter: 'grayscale(85%) contrast(170%) brightness(120%)' },
  { id: 'paint-strokes', label: 'Paint Strokes', filter: 'url(#pic-fx-paint) saturate(140%)' },
  { id: 'paint-brush', label: 'Paint Brush', filter: 'saturate(155%) contrast(115%) blur(0.6px)' },
  { id: 'glow-diffused', label: 'Glow Diffused', filter: 'brightness(118%) contrast(110%) blur(0.8px)' },
  { id: 'blur', label: 'Blur', filter: 'blur(3px)' },
  { id: 'light-screen', label: 'Light Screen', filter: 'brightness(128%) contrast(85%) saturate(85%)' },
  { id: 'watercolor-sponge', label: 'Watercolor Sponge', filter: 'url(#pic-fx-paint) saturate(165%) brightness(106%)' },
  { id: 'film-grain', label: 'Film Grain', filter: 'contrast(120%) sepia(15%) saturate(110%)' },
  { id: 'mosaic-bubbles', label: 'Mosaic Bubbles', filter: 'url(#pic-fx-mosaic)' },
  { id: 'glass', label: 'Glass', filter: 'url(#pic-fx-glass)' },
  { id: 'cement', label: 'Cement', filter: 'grayscale(60%) contrast(140%) brightness(95%)' },
  { id: 'texturizer', label: 'Texturizer', filter: 'contrast(125%) brightness(96%)' },
  { id: 'crisscross-etching', label: 'Crisscross Etching', filter: 'grayscale(70%) contrast(175%) brightness(105%)' },
  { id: 'pastels-smooth', label: 'Pastels Smooth', filter: 'saturate(85%) contrast(88%) brightness(112%)' },
  { id: 'plastic-wrap', label: 'Plastic Wrap', filter: 'contrast(150%) saturate(135%) brightness(108%)' },
  { id: 'cutout', label: 'Cutout', filter: 'url(#pic-fx-cutout)' },
  { id: 'photocopy', label: 'Photocopy', filter: 'grayscale(100%) contrast(300%) brightness(120%)' },
  { id: 'glow-edges', label: 'Glow Edges', filter: 'url(#pic-fx-glow-edges)' },
];

export const transparencyPresets: readonly { readonly pct: number; readonly label: string }[] = [
  { pct: 0, label: '0% (Normal)' },
  { pct: 15, label: '15%' },
  { pct: 30, label: '30%' },
  { pct: 50, label: '50%' },
  { pct: 65, label: '65%' },
  { pct: 80, label: '80%' },
  { pct: 95, label: '95%' },
];

export interface ShadowPreset {
  readonly id: string;
  readonly group: 'none' | 'outer' | 'inner' | 'perspective';
  readonly label: string;
  readonly cssShadow: string;
}

export const shadowPresets: readonly ShadowPreset[] = [
  { id: 'none', group: 'none', label: 'No Shadow', cssShadow: 'none' },
  { id: 'outer-br', group: 'outer', label: 'Offset: Bottom Right', cssShadow: '5px 5px 8px rgba(0,0,0,0.55)' },
  { id: 'outer-b', group: 'outer', label: 'Offset: Bottom', cssShadow: '0 6px 8px rgba(0,0,0,0.55)' },
  { id: 'outer-bl', group: 'outer', label: 'Offset: Bottom Left', cssShadow: '-5px 5px 8px rgba(0,0,0,0.55)' },
  { id: 'outer-r', group: 'outer', label: 'Offset: Right', cssShadow: '6px 0 8px rgba(0,0,0,0.5)' },
  { id: 'outer-c', group: 'outer', label: 'Offset: Center', cssShadow: '0 0 12px rgba(0,0,0,0.65)' },
  { id: 'outer-l', group: 'outer', label: 'Offset: Left', cssShadow: '-6px 0 8px rgba(0,0,0,0.5)' },
  { id: 'outer-tr', group: 'outer', label: 'Offset: Top Right', cssShadow: '5px -5px 8px rgba(0,0,0,0.5)' },
  { id: 'outer-t', group: 'outer', label: 'Offset: Top', cssShadow: '0 -6px 8px rgba(0,0,0,0.5)' },
  { id: 'outer-tl', group: 'outer', label: 'Offset: Top Left', cssShadow: '-5px -5px 8px rgba(0,0,0,0.5)' },
  { id: 'inner-tl', group: 'inner', label: 'Inside: Top Left', cssShadow: 'inset 4px 4px 8px rgba(0,0,0,0.65)' },
  { id: 'inner-t', group: 'inner', label: 'Inside: Top', cssShadow: 'inset 0 5px 8px rgba(0,0,0,0.65)' },
  { id: 'inner-tr', group: 'inner', label: 'Inside: Top Right', cssShadow: 'inset -4px 4px 8px rgba(0,0,0,0.65)' },
  { id: 'inner-l', group: 'inner', label: 'Inside: Left', cssShadow: 'inset 5px 0 8px rgba(0,0,0,0.65)' },
  { id: 'inner-c', group: 'inner', label: 'Inside: Center', cssShadow: 'inset 0 0 12px rgba(0,0,0,0.7)' },
  { id: 'inner-r', group: 'inner', label: 'Inside: Right', cssShadow: 'inset -5px 0 8px rgba(0,0,0,0.65)' },
  { id: 'inner-bl', group: 'inner', label: 'Inside: Bottom Left', cssShadow: 'inset 4px -4px 8px rgba(0,0,0,0.65)' },
  { id: 'inner-b', group: 'inner', label: 'Inside: Bottom', cssShadow: 'inset 0 -5px 8px rgba(0,0,0,0.65)' },
  { id: 'inner-br', group: 'inner', label: 'Inside: Bottom Right', cssShadow: 'inset -4px -4px 8px rgba(0,0,0,0.65)' },
  { id: 'persp-ul', group: 'perspective', label: 'Perspective: Upper Left', cssShadow: '-8px -6px 12px rgba(0,0,0,0.45)' },
  { id: 'persp-ur', group: 'perspective', label: 'Perspective: Upper Right', cssShadow: '8px -6px 12px rgba(0,0,0,0.45)' },
  { id: 'persp-below', group: 'perspective', label: 'Below', cssShadow: '0 14px 10px -6px rgba(0,0,0,0.55)' },
  { id: 'persp-ll', group: 'perspective', label: 'Perspective: Lower Left', cssShadow: '-8px 10px 12px rgba(0,0,0,0.5)' },
  { id: 'persp-lr', group: 'perspective', label: 'Perspective: Lower Right', cssShadow: '8px 10px 12px rgba(0,0,0,0.5)' },
];

export interface ReflectionPreset {
  readonly id: string;
  readonly label: string;
  readonly heightPct: number;
  readonly offsetPx: number;
  readonly startOpacity: number;
}

export const reflectionPresets: readonly ReflectionPreset[] = [
  { id: 'none', label: 'No Reflection', heightPct: 0, offsetPx: 0, startOpacity: 0 },
  { id: 'tight-touch', label: 'Tight Reflection: Touching', heightPct: 32, offsetPx: 0, startOpacity: 0.45 },
  { id: 'half-touch', label: 'Half Reflection: Touching', heightPct: 50, offsetPx: 0, startOpacity: 0.48 },
  { id: 'full-touch', label: 'Full Reflection: Touching', heightPct: 75, offsetPx: 0, startOpacity: 0.5 },
  { id: 'tight-4pt', label: 'Tight Reflection: 4 pt offset', heightPct: 32, offsetPx: 4, startOpacity: 0.42 },
  { id: 'half-4pt', label: 'Half Reflection: 4 pt offset', heightPct: 50, offsetPx: 4, startOpacity: 0.45 },
  { id: 'full-4pt', label: 'Full Reflection: 4 pt offset', heightPct: 75, offsetPx: 4, startOpacity: 0.48 },
  { id: 'tight-8pt', label: 'Tight Reflection: 8 pt offset', heightPct: 32, offsetPx: 8, startOpacity: 0.38 },
  { id: 'half-8pt', label: 'Half Reflection: 8 pt offset', heightPct: 50, offsetPx: 8, startOpacity: 0.42 },
  { id: 'full-8pt', label: 'Full Reflection: 8 pt offset', heightPct: 75, offsetPx: 8, startOpacity: 0.45 },
];

export const glowColors: readonly { readonly rgb: string; readonly name: string }[] = [
  { rgb: '4EA1FF', name: 'Blue' },
  { rgb: 'ED7D31', name: 'Orange' },
  { rgb: 'A5A5A5', name: 'Gray' },
  { rgb: 'FFC000', name: 'Gold' },
  { rgb: '5B9BD5', name: 'Sky Blue' },
  { rgb: '70AD47', name: 'Green' },
];

export const glowSizes: readonly number[] = [5, 8, 11, 18];

export const softEdgeSizes: readonly { readonly pt: number; readonly label: string }[] = [
  { pt: 0, label: 'No Soft Edges' },
  { pt: 1, label: '1 Point' },
  { pt: 2.5, label: '2.5 Points' },
  { pt: 5, label: '5 Points' },
  { pt: 10, label: '10 Points' },
  { pt: 25, label: '25 Points' },
  { pt: 50, label: '50 Points' },
];

export const bevelPresets: readonly { readonly id: string; readonly label: string; readonly cssInset: string }[] = [
  { id: 'none', label: 'No Bevel', cssInset: '' },
  { id: 'circle', label: 'Round', cssInset: 'inset 3px 3px 6px rgba(255,255,255,0.45), inset -3px -3px 6px rgba(0,0,0,0.55)' },
  { id: 'relaxed-inset', label: 'Relaxed Inset', cssInset: 'inset 2px 2px 4px rgba(0,0,0,0.5), inset -2px -2px 4px rgba(255,255,255,0.3)' },
  { id: 'cross', label: 'Cross', cssInset: 'inset 4px 4px 2px rgba(255,255,255,0.4), inset -4px -4px 2px rgba(0,0,0,0.55)' },
  { id: 'cool-slant', label: 'Cool Slant', cssInset: 'inset 5px 3px 4px rgba(255,255,255,0.45), inset -3px -5px 4px rgba(0,0,0,0.6)' },
  { id: 'angle', label: 'Angle', cssInset: 'inset 4px 4px 0 rgba(255,255,255,0.35), inset -4px -4px 0 rgba(0,0,0,0.5)' },
  { id: 'soft-round', label: 'Soft Round', cssInset: 'inset 5px 5px 10px rgba(255,255,255,0.4), inset -5px -5px 10px rgba(0,0,0,0.5)' },
  { id: 'convex', label: 'Convex', cssInset: 'inset 0 6px 10px rgba(255,255,255,0.45), inset 0 -6px 10px rgba(0,0,0,0.55)' },
  { id: 'slope', label: 'Slope', cssInset: 'inset 6px 6px 12px rgba(255,255,255,0.35), inset -6px -6px 12px rgba(0,0,0,0.55)' },
  { id: 'divot', label: 'Divot', cssInset: 'inset -3px -3px 6px rgba(255,255,255,0.35), inset 3px 3px 6px rgba(0,0,0,0.6)' },
  { id: 'riblet', label: 'Riblet', cssInset: 'inset 0 0 0 3px rgba(255,255,255,0.28), inset 0 0 0 6px rgba(0,0,0,0.45)' },
  { id: 'hard-edge', label: 'Hard Edge', cssInset: 'inset 3px 3px 0 rgba(255,255,255,0.5), inset -3px -3px 0 rgba(0,0,0,0.6)' },
  { id: 'art-deco', label: 'Art Deco', cssInset: 'inset 2px 2px 0 rgba(255,255,255,0.45), inset 0 0 0 5px rgba(0,0,0,0.35)' },
];

export interface Rotation3dPreset {
  readonly id: string;
  readonly group: 'none' | 'parallel' | 'perspective' | 'oblique';
  readonly label: string;
  readonly transform: string;
}

export const rotation3dPresets: readonly Rotation3dPreset[] = [
  { id: 'none', group: 'none', label: 'No Rotation', transform: '' },
  { id: 'iso-left-down', group: 'parallel', label: 'Isometric Left Down', transform: 'perspective(600px) rotateY(22deg) rotateX(12deg)' },
  { id: 'iso-right-up', group: 'parallel', label: 'Isometric Right Up', transform: 'perspective(600px) rotateY(-22deg) rotateX(-10deg)' },
  { id: 'iso-top-up', group: 'parallel', label: 'Isometric Top Up', transform: 'perspective(600px) rotateX(34deg) rotateZ(-14deg)' },
  { id: 'iso-bottom-down', group: 'parallel', label: 'Isometric Bottom Down', transform: 'perspective(600px) rotateX(-30deg) rotateZ(12deg)' },
  { id: 'off-axis-1-left', group: 'parallel', label: 'Off Axis 1 Left', transform: 'perspective(600px) rotateY(28deg)' },
  { id: 'off-axis-1-right', group: 'parallel', label: 'Off Axis 1 Right', transform: 'perspective(600px) rotateY(-28deg)' },
  { id: 'off-axis-1-top', group: 'parallel', label: 'Off Axis 1 Top', transform: 'perspective(600px) rotateX(26deg)' },
  { id: 'off-axis-2-left', group: 'parallel', label: 'Off Axis 2 Left', transform: 'perspective(600px) rotateY(16deg) rotateX(8deg)' },
  { id: 'off-axis-2-right', group: 'parallel', label: 'Off Axis 2 Right', transform: 'perspective(600px) rotateY(-16deg) rotateX(8deg)' },
  { id: 'off-axis-2-top', group: 'parallel', label: 'Off Axis 2 Top', transform: 'perspective(600px) rotateX(20deg) rotateY(-10deg)' },
  { id: 'persp-front', group: 'perspective', label: 'Perspective Front', transform: 'perspective(500px) rotateX(10deg)' },
  { id: 'persp-left', group: 'perspective', label: 'Perspective Left', transform: 'perspective(500px) rotateY(22deg)' },
  { id: 'persp-right', group: 'perspective', label: 'Perspective Right', transform: 'perspective(500px) rotateY(-22deg)' },
  { id: 'persp-above', group: 'perspective', label: 'Perspective Above', transform: 'perspective(500px) rotateX(24deg)' },
  { id: 'persp-below', group: 'perspective', label: 'Perspective Below', transform: 'perspective(500px) rotateX(-24deg)' },
  { id: 'persp-heroic-l', group: 'perspective', label: 'Perspective Heroic Extreme Left', transform: 'perspective(420px) rotateY(30deg) rotateX(10deg)' },
  { id: 'persp-heroic-r', group: 'perspective', label: 'Perspective Heroic Extreme Right', transform: 'perspective(420px) rotateY(-30deg) rotateX(10deg)' },
  { id: 'persp-relaxed', group: 'perspective', label: 'Perspective Relaxed', transform: 'perspective(500px) rotateX(18deg) rotateY(-8deg)' },
  { id: 'persp-moderately-l', group: 'perspective', label: 'Perspective Moderately Left', transform: 'perspective(500px) rotateY(18deg) rotateZ(-4deg)' },
  { id: 'persp-moderately-r', group: 'perspective', label: 'Perspective Moderately Right', transform: 'perspective(500px) rotateY(-18deg) rotateZ(4deg)' },
  { id: 'persp-contrasting', group: 'perspective', label: 'Perspective Contrasting', transform: 'perspective(460px) rotateY(24deg) rotateX(-12deg)' },
  { id: 'oblique-tr', group: 'oblique', label: 'Oblique Top Right', transform: 'skew(-6deg, -4deg)' },
  { id: 'oblique-tl', group: 'oblique', label: 'Oblique Top Left', transform: 'skew(6deg, -4deg)' },
  { id: 'oblique-br', group: 'oblique', label: 'Oblique Bottom Right', transform: 'skew(-6deg, 4deg)' },
  { id: 'oblique-bl', group: 'oblique', label: 'Oblique Bottom Left', transform: 'skew(6deg, 4deg)' },
];

export const presetEffectItems: readonly {
  readonly id: string;
  readonly label: string;
  readonly effects: Partial<PictureEffects>;
}[] = [
  { id: 'none', label: 'No Preset', effects: {} },
  { id: 'preset-1', label: 'Preset 1', effects: { shadow: 'outer-c', bevel: 'circle' } },
  { id: 'preset-2', label: 'Preset 2', effects: { shadow: 'outer-br', bevel: 'relaxed-inset' } },
  { id: 'preset-3', label: 'Preset 3', effects: { shadow: 'persp-below', bevel: 'soft-round' } },
  { id: 'preset-4', label: 'Preset 4', effects: { shadow: 'outer-br', glow: { colorRgb: '4EA1FF', size: 5 } } },
  { id: 'preset-5', label: 'Preset 5', effects: { bevel: 'convex', shadow: 'outer-b' } },
  { id: 'preset-6', label: 'Preset 6', effects: { bevel: 'cool-slant', shadow: 'outer-br' } },
  { id: 'preset-7', label: 'Preset 7', effects: { bevel: 'angle', shadow: 'persp-below' } },
  { id: 'preset-8', label: 'Preset 8', effects: { bevel: 'riblet', shadow: 'outer-br' } },
  { id: 'preset-9', label: 'Preset 9', effects: { bevel: 'circle', rotation3d: 'iso-left-down', shadow: 'outer-bl' } },
  { id: 'preset-10', label: 'Preset 10', effects: { bevel: 'convex', rotation3d: 'iso-top-up', shadow: 'persp-below' } },
  { id: 'preset-11', label: 'Preset 11', effects: { bevel: 'cool-slant', rotation3d: 'persp-left', shadow: 'outer-r' } },
  { id: 'preset-12', label: 'Preset 12', effects: { bevel: 'art-deco', rotation3d: 'persp-heroic-r', shadow: 'outer-br' } },
];

export interface PictureStyleGalleryItem {
  readonly id: string;
  readonly label: string;
  readonly border?: { readonly colorRgb: string; readonly width: number; readonly dash?: 'solid' };
  readonly effects: PictureEffects;
}

export const pictureStylePresets: readonly PictureStyleGalleryItem[] = [
  {
    id: 'simple-frame-white',
    label: 'Simple Frame, White',
    border: { colorRgb: 'FFFFFF', width: 4 },
    effects: { preset: 'simple-frame-white', shadow: 'outer-br' },
  },
  {
    id: 'matte-bevel-white',
    label: 'Beveled Matte, White',
    border: { colorRgb: 'E5E7EB', width: 5 },
    effects: { preset: 'matte-bevel-white', bevel: 'relaxed-inset', shadow: 'outer-br' },
  },
  {
    id: 'metal-frame',
    label: 'Metal Frame',
    border: { colorRgb: '6B7280', width: 4 },
    effects: { preset: 'metal-frame', bevel: 'hard-edge', shadow: 'outer-br' },
  },
  {
    id: 'drop-shadow-rect',
    label: 'Drop Shadow Rectangle',
    effects: { preset: 'drop-shadow-rect', shadow: 'outer-br' },
  },
  {
    id: 'reflected-rounded',
    label: 'Reflected Rounded Rectangle',
    effects: { preset: 'reflected-rounded', borderRadius: '12px', reflection: 'tight-touch' },
  },
  {
    id: 'soft-edge-rect',
    label: 'Soft Edge Rectangle',
    effects: { preset: 'soft-edge-rect', softEdges: 10 },
  },
  {
    id: 'double-frame-black',
    label: 'Double Frame, Black',
    border: { colorRgb: '0F172A', width: 4 },
    effects: { preset: 'double-frame-black', bevel: 'circle', shadow: 'outer-br' },
  },
  {
    id: 'thick-matte-black',
    label: 'Thick Matte, Black',
    border: { colorRgb: '000000', width: 7 },
    effects: { preset: 'thick-matte-black', shadow: 'outer-br' },
  },
  {
    id: 'simple-frame-black',
    label: 'Simple Frame, Black',
    border: { colorRgb: '111827', width: 4 },
    effects: { preset: 'simple-frame-black', shadow: 'outer-br' },
  },
  {
    id: 'bevel-oval-black',
    label: 'Bevel Oval, Black',
    border: { colorRgb: '111827', width: 4 },
    effects: { preset: 'bevel-oval-black', borderRadius: '9999px', bevel: 'circle', shadow: 'persp-below' },
  },
  {
    id: 'compound-frame-black',
    label: 'Compound Frame, Black',
    border: { colorRgb: '0F172A', width: 6 },
    effects: { preset: 'compound-frame-black', bevel: 'riblet', shadow: 'outer-br' },
  },
  {
    id: 'moderate-frame-black',
    label: 'Moderate Frame, Black',
    border: { colorRgb: '1F2937', width: 5 },
    effects: { preset: 'moderate-frame-black', shadow: 'persp-below' },
  },
  {
    id: 'center-shadow-rect',
    label: 'Center Shadow Rectangle',
    effects: { preset: 'center-shadow-rect', shadow: 'outer-center' },
  },
  {
    id: 'rounded-diagonal-white',
    label: 'Rounded Diagonal Corner, White',
    border: { colorRgb: 'FFFFFF', width: 4 },
    effects: { preset: 'rounded-diagonal-white', borderRadius: '10px 0 10px 0', shadow: 'outer-br' },
  },
  {
    id: 'snip-diagonal-white',
    label: 'Snip Diagonal Corner, White',
    border: { colorRgb: 'FFFFFF', width: 4 },
    effects: { preset: 'snip-diagonal-white', bevel: 'cross', shadow: 'outer-br' },
  },
  {
    id: 'relaxed-perspective-white',
    label: 'Relaxed Perspective, White',
    border: { colorRgb: 'FFFFFF', width: 4 },
    effects: { preset: 'relaxed-perspective-white', rotation3d: 'persp-relaxed', shadow: 'persp-lr' },
  },
  {
    id: 'rotated-white',
    label: 'Rotated, White',
    border: { colorRgb: 'FFFFFF', width: 4 },
    effects: { preset: 'rotated-white', rotation3d: 'persp-moderately-l', shadow: 'outer-br' },
  },
  {
    id: 'bevel-perspective',
    label: 'Perspective Shadow, White',
    border: { colorRgb: 'F3F4F6', width: 3 },
    effects: { preset: 'bevel-perspective', bevel: 'soft-round', shadow: 'persp-lr' },
  },
  {
    id: 'perspective-contrasted-white',
    label: 'Perspective Contrasted, White',
    border: { colorRgb: 'FFFFFF', width: 4 },
    effects: { preset: 'perspective-contrasted-white', rotation3d: 'persp-contrasted-l', shadow: 'persp-ul' },
  },
  {
    id: 'metal-oval',
    label: 'Metal Oval',
    border: { colorRgb: '9CA3AF', width: 4 },
    effects: { preset: 'metal-oval', borderRadius: '9999px', bevel: 'circle', shadow: 'persp-below' },
  },
  {
    id: 'bevel-rectangle',
    label: 'Bevel Rectangle',
    effects: { preset: 'bevel-rectangle', bevel: 'relaxed-inset', shadow: 'outer-br' },
  },
  {
    id: 'rotated-black',
    label: 'Rotated, Black',
    border: { colorRgb: '111827', width: 4 },
    effects: { preset: 'rotated-black', rotation3d: 'persp-moderately-l', shadow: 'outer-br' },
  },
  {
    id: 'reflected-bevel-white',
    label: 'Reflected Bevel, White',
    border: { colorRgb: 'FFFFFF', width: 3 },
    effects: { preset: 'reflected-bevel-white', bevel: 'soft-round', reflection: 'tight-touch' },
  },
  {
    id: 'rotated-perspective-white',
    label: 'Rotated Perspective, White',
    border: { colorRgb: 'FFFFFF', width: 4 },
    effects: { preset: 'rotated-perspective-white', rotation3d: 'persp-front', shadow: 'persp-lr' },
  },
  {
    id: 'reflected-bevel-black',
    label: 'Reflected Bevel, Black',
    border: { colorRgb: '111827', width: 4 },
    effects: { preset: 'reflected-bevel-black', bevel: 'hard-edge', reflection: 'half-touch' },
  },
  {
    id: 'reflected-rounded-black',
    label: 'Reflected Rounded, Black',
    border: { colorRgb: '1F2937', width: 4 },
    effects: { preset: 'reflected-rounded-black', borderRadius: '10px', reflection: 'tight-touch' },
  },
  {
    id: 'soft-edge-oval',
    label: 'Soft Edge Oval',
    effects: { preset: 'soft-edge-oval', borderRadius: '9999px', softEdges: 12 },
  },
  {
    id: 'glow-oval-black',
    label: 'Soft Matte Oval, Black',
    border: { colorRgb: '374151', width: 5 },
    effects: { preset: 'glow-oval-black', borderRadius: '9999px', shadow: 'outer-center' },
  },
];

export function buildFilterString(adjustments?: PictureAdjustments, skipArtisticFilter = false): string {
  if (!adjustments) return '';
  const parts: string[] = [];
  if (adjustments.sharpness !== undefined && adjustments.sharpness !== 0) {
    if (adjustments.sharpness < 0) {
      parts.push(`blur(${(Math.abs(adjustments.sharpness) / 25).toFixed(2)}px)`);
    } else if (adjustments.sharpness >= 40) {
      parts.push('url(#pic-fx-sharpen-50)');
    } else {
      parts.push('url(#pic-fx-sharpen-25)');
    }
  }
  if (adjustments.brightness !== undefined && adjustments.brightness !== 0) {
    parts.push(`brightness(${Math.max(20, 100 + adjustments.brightness)}%)`);
  }
  if (adjustments.contrast !== undefined && adjustments.contrast !== 0) {
    parts.push(`contrast(${Math.max(20, 100 + adjustments.contrast)}%)`);
  }
  if (adjustments.saturation !== undefined && adjustments.saturation !== 100) {
    parts.push(`saturate(${adjustments.saturation}%)`);
  }
  if (adjustments.temperature !== undefined && adjustments.temperature !== 6500) {
    if (adjustments.temperature < 6500) {
      const ratio = (6500 - adjustments.temperature) / 1800;
      parts.push(`sepia(${Math.round(ratio * 28)}%) hue-rotate(${Math.round(ratio * 175)}deg)`);
    } else {
      const ratio = Math.min(1, (adjustments.temperature - 6500) / 4700);
      parts.push(`sepia(${Math.round(ratio * 48)}%) saturate(${Math.round(100 + ratio * 25)}%)`);
    }
  }
  if (adjustments.recolor && adjustments.recolor !== 'none') {
    const preset = recolorPresets.find(r => r.id === adjustments.recolor);
    if (preset?.filter) parts.push(preset.filter);
  }
  if (!skipArtisticFilter && adjustments.artisticEffect && adjustments.artisticEffect !== 'none') {
    const preset = artisticEffectPresets.find(a => a.id === adjustments.artisticEffect);
    if (preset?.filter) parts.push(preset.filter);
  }
  return parts.join(' ');
}

export interface PictureVisualStyles {
  readonly frameStyle: CSSProperties;
  readonly imgFilter: string;
  readonly bevelShadow: string;
  readonly reflection?: ReflectionPreset;
  readonly softEdgeBlurPx: number;
  readonly borderRadius?: string;
}

export function buildPictureVisualStyles(picture: Pick<PictureObject, 'adjustments' | 'effects' | 'originalMediaId'>): PictureVisualStyles {
  const fx = picture.effects;
  const imgFilter = buildFilterString(picture.adjustments, Boolean(picture.originalMediaId));

  const shadows: string[] = [];
  if (fx?.shadow && fx.shadow !== 'none') {
    const s = shadowPresets.find(item => item.id === fx.shadow);
    if (s && s.cssShadow !== 'none' && !s.cssShadow.startsWith('inset')) {
      shadows.push(s.cssShadow);
    }
  }
  if (fx?.glow && fx.glow.size > 0) {
    shadows.push(`0 0 ${Math.round(fx.glow.size * 1.4)}px ${Math.round(fx.glow.size * 0.4)}px #${fx.glow.colorRgb}`);
  }

  const insetShadows: string[] = [];
  if (fx?.shadow) {
    const s = shadowPresets.find(item => item.id === fx.shadow);
    if (s && s.cssShadow.startsWith('inset')) insetShadows.push(s.cssShadow);
  }
  if (fx?.bevel && fx.bevel !== 'none') {
    const b = bevelPresets.find(item => item.id === fx.bevel);
    if (b?.cssInset) insetShadows.push(b.cssInset);
  }

  const rot = fx?.rotation3d && fx.rotation3d !== 'none'
    ? rotation3dPresets.find(item => item.id === fx.rotation3d)?.transform
    : undefined;

  const reflection = fx?.reflection && fx.reflection !== 'none'
    ? reflectionPresets.find(item => item.id === fx.reflection)
    : undefined;

  const softEdgeBlurPx = fx?.softEdges ? Math.min(24, fx.softEdges * 0.7) : 0;

  return {
    frameStyle: {
      ...(shadows.length > 0 && { boxShadow: shadows.join(', ') }),
      ...(rot && { transform: rot }),
      ...(fx?.borderRadius && { borderRadius: fx.borderRadius }),
    },
    imgFilter,
    bevelShadow: insetShadows.join(', '),
    ...(reflection && reflection.heightPct > 0 ? { reflection } : {}),
    softEdgeBlurPx,
    ...(fx?.borderRadius ? { borderRadius: fx.borderRadius } : {}),
  };
}
