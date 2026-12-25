import type { CSSProperties } from 'react';
import type { DrawingTextStyle } from '../../core/drawing';
import {
  reflectionPresets,
  rotation3dPresets,
  shadowPresets,
  type ReflectionPreset,
} from './picture-effects';

export interface TextTransformPreset {
  readonly id: string;
  readonly group: 'none' | 'followPath' | 'warp';
  readonly label: string;
  readonly pathD?: string;
  readonly startOffset?: string;
}

export const textTransformPresets: readonly TextTransformPreset[] = [
  { id: 'none', group: 'none', label: 'No Transform' },
  // Follow Path (4)
  { id: 'arch-up', group: 'followPath', label: 'Arch Up', pathD: 'M 8,72 A 42,42 0 0 1 92,72' },
  { id: 'arch-down', group: 'followPath', label: 'Arch Down', pathD: 'M 8,28 A 42,42 0 0 0 92,28' },
  { id: 'circle', group: 'followPath', label: 'Circle', pathD: 'M 50,12 A 38,38 0 1 1 49.9,12', startOffset: '25%' },
  { id: 'button', group: 'followPath', label: 'Button', pathD: 'M 10,64 A 40,26 0 0 1 90,64' },
  // Warp (36 ECMA-376 ST_TextShapeType presets, ordered to match Excel's gallery)
  { id: 'square', group: 'warp', label: 'Square' },
  { id: 'fade-right', group: 'warp', label: 'Fade Right' },
  { id: 'fade-left', group: 'warp', label: 'Fade Left' },
  { id: 'fade-up', group: 'warp', label: 'Fade Up' },
  { id: 'fade-down', group: 'warp', label: 'Fade Down' },
  { id: 'slant-up', group: 'warp', label: 'Slant Up' },
  { id: 'slant-down', group: 'warp', label: 'Slant Down' },
  { id: 'cascade-up', group: 'warp', label: 'Cascade Up' },
  { id: 'cascade-down', group: 'warp', label: 'Cascade Down' },
  { id: 'arch-up-pour', group: 'warp', label: 'Arch Up (Pour)' },
  { id: 'arch-down-pour', group: 'warp', label: 'Arch Down (Pour)' },
  { id: 'circle-pour', group: 'warp', label: 'Circle (Pour)' },
  { id: 'button-pour', group: 'warp', label: 'Button (Pour)' },
  { id: 'curve-up', group: 'warp', label: 'Curve Up' },
  { id: 'curve-down', group: 'warp', label: 'Curve Down' },
  { id: 'can-up', group: 'warp', label: 'Can Up' },
  { id: 'can-down', group: 'warp', label: 'Can Down' },
  { id: 'wave-1', group: 'warp', label: 'Wave 1' },
  { id: 'wave-2', group: 'warp', label: 'Wave 2' },
  { id: 'double-wave-1', group: 'warp', label: 'Double Wave 1' },
  { id: 'double-wave-2', group: 'warp', label: 'Double Wave 2' },
  { id: 'inflate', group: 'warp', label: 'Inflate' },
  { id: 'deflate', group: 'warp', label: 'Deflate' },
  { id: 'inflate-bottom', group: 'warp', label: 'Inflate Bottom' },
  { id: 'deflate-bottom', group: 'warp', label: 'Deflate Bottom' },
  { id: 'inflate-top', group: 'warp', label: 'Inflate Top' },
  { id: 'deflate-top', group: 'warp', label: 'Deflate Top' },
  { id: 'deflate-inflate', group: 'warp', label: 'Deflate-Inflate' },
  { id: 'deflate-inflate-deflate', group: 'warp', label: 'Deflate-Inflate-Deflate' },
  { id: 'triangle-up', group: 'warp', label: 'Triangle Up' },
  { id: 'triangle-down', group: 'warp', label: 'Triangle Down' },
  { id: 'chevron-up', group: 'warp', label: 'Chevron Up' },
  { id: 'chevron-down', group: 'warp', label: 'Chevron Down' },
  { id: 'ring-inside', group: 'warp', label: 'Ring Inside' },
  { id: 'ring-outside', group: 'warp', label: 'Ring Outside' },
  { id: 'stop', group: 'warp', label: 'Stop' },
];

export interface TextVisualEffectStyles {
  readonly style: CSSProperties;
  readonly reflection?: ReflectionPreset;
  readonly transformPreset?: TextTransformPreset;
}

function bevelTextShadow(bevelId: string): string {
  switch (bevelId) {
    case 'relaxed-inset':
    case 'divot':
      return '-1px -1px 0 rgba(0,0,0,0.55), 1px 1px 0 rgba(255,255,255,0.42)';
    case 'hard-edge':
    case 'angle':
      return '1px 1px 0 rgba(0,0,0,0.65), -1px -1px 0 rgba(255,255,255,0.5)';
    case 'art-deco':
    case 'riblet':
      return '0 1px 0 rgba(0,0,0,0.6), 0 -1px 0 rgba(255,255,255,0.55), 1px 0 1px rgba(0,0,0,0.35)';
    default:
      return '0 1px 1px rgba(0,0,0,0.5), 0 -1px 1px rgba(255,255,255,0.45)';
  }
}

export function buildTextEffectStyles(
  textStyle: DrawingTextStyle | undefined,
  scale = 1,
): TextVisualEffectStyles {
  if (!textStyle) return { style: {} };

  const shadows: string[] = [];

  if (textStyle.shadowPreset && textStyle.shadowPreset !== 'none') {
    const preset = shadowPresets.find(s => s.id === textStyle.shadowPreset);
    if (preset && preset.cssShadow !== 'none') {
      shadows.push(preset.cssShadow.replace(/^inset\s+/u, ''));
    }
  } else if (textStyle.shadow === 'drop') {
    shadows.push('1px 2px 3px rgba(0, 0, 0, 0.55)');
  }

  if (textStyle.glow && textStyle.glow.size > 0) {
    const blur = Math.round(textStyle.glow.size * 0.9 * scale);
    shadows.push(`0 0 ${blur}px #${textStyle.glow.colorRgb}`);
    shadows.push(`0 0 ${Math.max(2, Math.round(blur * 0.45))}px #${textStyle.glow.colorRgb}`);
  } else if (textStyle.shadow === 'glow' && textStyle.glowColorRgb) {
    shadows.push(`0 0 ${Math.round(6 * scale)}px #${textStyle.glowColorRgb}`);
  }

  if (textStyle.bevel && textStyle.bevel !== 'none') {
    shadows.push(bevelTextShadow(textStyle.bevel));
  }

  const transforms: string[] = [];
  if (textStyle.rotation3d && textStyle.rotation3d !== 'none') {
    const rot = rotation3dPresets.find(item => item.id === textStyle.rotation3d);
    if (rot?.transform) transforms.push(rot.transform);
  }
  const transformPreset = textStyle.transform && textStyle.transform !== 'none'
    ? textTransformPresets.find(item => item.id === textStyle.transform)
    : undefined;
  // Warp presets are rendered geometrically by text-warp-renderer.ts; do not double-transform via CSS.

  const reflection = textStyle.reflection && textStyle.reflection !== 'none'
    ? reflectionPresets.find(item => item.id === textStyle.reflection)
    : undefined;

  return {
    style: {
      ...(shadows.length > 0 && { textShadow: shadows.join(', ') }),
      ...(transforms.length > 0 && { transform: transforms.join(' ') }),
    },
    ...(reflection && reflection.heightPct > 0 ? { reflection } : {}),
    ...(transformPreset ? { transformPreset } : {}),
  };
}
