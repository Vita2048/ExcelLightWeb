export interface ShapeGradientPreset {
  readonly id: string;
  readonly group: 'light' | 'dark';
  readonly label: string;
  readonly kind: 'linear' | 'radial';
  readonly x1: string;
  readonly y1: string;
  readonly x2: string;
  readonly y2: string;
  readonly cx?: string;
  readonly cy?: string;
  readonly reverseStops?: boolean;
}

export const shapeGradientPresets: readonly ShapeGradientPreset[] = [
  // Light Variations (13)
  { id: 'light-diag-up', group: 'light', label: 'Linear Up', kind: 'linear', x1: '0%', y1: '100%', x2: '100%', y2: '0%' },
  { id: 'light-down', group: 'light', label: 'Linear Down', kind: 'linear', x1: '0%', y1: '0%', x2: '0%', y2: '100%' },
  { id: 'light-right', group: 'light', label: 'Linear Right', kind: 'linear', x1: '0%', y1: '0%', x2: '100%', y2: '0%' },
  { id: 'light-diag-down', group: 'light', label: 'Linear Diagonal - Top Left to Bottom Right', kind: 'linear', x1: '0%', y1: '0%', x2: '100%', y2: '100%' },
  { id: 'light-up', group: 'light', label: 'Linear Up Vertical', kind: 'linear', x1: '0%', y1: '100%', x2: '0%', y2: '0%' },
  { id: 'light-tl', group: 'light', label: 'From Top Left Corner', kind: 'radial', x1: '0%', y1: '0%', x2: '100%', y2: '100%', cx: '18%', cy: '18%' },
  { id: 'light-center', group: 'light', label: 'From Center', kind: 'radial', x1: '50%', y1: '50%', x2: '100%', y2: '100%', cx: '50%', cy: '50%' },
  { id: 'light-tr', group: 'light', label: 'From Top Right Corner', kind: 'radial', x1: '100%', y1: '0%', x2: '0%', y2: '100%', cx: '82%', cy: '18%' },
  { id: 'light-bl', group: 'light', label: 'From Bottom Left Corner', kind: 'radial', x1: '0%', y1: '100%', x2: '100%', y2: '0%', cx: '18%', cy: '82%' },
  { id: 'light-br', group: 'light', label: 'From Bottom Right Corner', kind: 'radial', x1: '100%', y1: '100%', x2: '0%', y2: '0%', cx: '82%', cy: '82%' },
  { id: 'light-left', group: 'light', label: 'Linear Left', kind: 'linear', x1: '100%', y1: '0%', x2: '0%', y2: '0%' },
  { id: 'light-top-band', group: 'light', label: 'Soft Top Highlight', kind: 'linear', x1: '0%', y1: '0%', x2: '0%', y2: '100%', reverseStops: true },
  { id: 'light-diag-tr-bl', group: 'light', label: 'Linear Diagonal - Top Right to Bottom Left', kind: 'linear', x1: '100%', y1: '0%', x2: '0%', y2: '100%' },
  // Dark Variations (13)
  { id: 'dark-diag-up', group: 'dark', label: 'Dark Linear Up', kind: 'linear', x1: '0%', y1: '100%', x2: '100%', y2: '0%' },
  { id: 'dark-down', group: 'dark', label: 'Dark Linear Down', kind: 'linear', x1: '0%', y1: '0%', x2: '0%', y2: '100%' },
  { id: 'dark-right', group: 'dark', label: 'Dark Linear Right', kind: 'linear', x1: '0%', y1: '0%', x2: '100%', y2: '0%' },
  { id: 'dark-diag-down', group: 'dark', label: 'Dark Diagonal - Top Left to Bottom Right', kind: 'linear', x1: '0%', y1: '0%', x2: '100%', y2: '100%' },
  { id: 'dark-up', group: 'dark', label: 'Dark Linear Up Vertical', kind: 'linear', x1: '0%', y1: '100%', x2: '0%', y2: '0%' },
  { id: 'dark-tl', group: 'dark', label: 'Dark From Top Left Corner', kind: 'radial', x1: '0%', y1: '0%', x2: '100%', y2: '100%', cx: '18%', cy: '18%' },
  { id: 'dark-center', group: 'dark', label: 'Dark From Center', kind: 'radial', x1: '50%', y1: '50%', x2: '100%', y2: '100%', cx: '50%', cy: '50%' },
  { id: 'dark-tr', group: 'dark', label: 'Dark From Top Right Corner', kind: 'radial', x1: '100%', y1: '0%', x2: '0%', y2: '100%', cx: '82%', cy: '18%' },
  { id: 'dark-bl', group: 'dark', label: 'Dark From Bottom Left Corner', kind: 'radial', x1: '0%', y1: '100%', x2: '100%', y2: '0%', cx: '18%', cy: '82%' },
  { id: 'dark-br', group: 'dark', label: 'Dark From Bottom Right Corner', kind: 'radial', x1: '100%', y1: '100%', x2: '0%', y2: '0%', cx: '82%', cy: '82%' },
  { id: 'dark-left', group: 'dark', label: 'Dark Linear Left', kind: 'linear', x1: '100%', y1: '0%', x2: '0%', y2: '0%' },
  { id: 'dark-bottom-band', group: 'dark', label: 'Dark Deep Shadow', kind: 'linear', x1: '0%', y1: '0%', x2: '0%', y2: '100%', reverseStops: true },
  { id: 'dark-diag-tr-bl', group: 'dark', label: 'Dark Diagonal - Top Right to Bottom Left', kind: 'linear', x1: '100%', y1: '0%', x2: '0%', y2: '100%' },
];

function parseHexRgb(hex: string): { r: number; g: number; b: number } {
  const clean = /^[0-9A-Fa-f]{6}$/.test(hex) ? hex : '4472C4';
  return {
    r: parseInt(clean.slice(0, 2), 16),
    g: parseInt(clean.slice(2, 4), 16),
    b: parseInt(clean.slice(4, 6), 16),
  };
}

function mixHex(hex: string, target: number, amount: number): string {
  const { r, g, b } = parseHexRgb(hex);
  const toHex = (c: number) => Math.max(0, Math.min(255, Math.round(c))).toString(16).padStart(2, '0');
  const mix = (c: number) => c + (target - c) * amount;
  return `#${toHex(mix(r))}${toHex(mix(g))}${toHex(mix(b))}`;
}

export function resolveGradientStops(baseColorRgb: string | undefined, variantId: string | undefined): {
  readonly preset: ShapeGradientPreset;
  readonly startColor: string;
  readonly midColor: string;
  readonly endColor: string;
} {
  const preset = shapeGradientPresets.find(g => g.id === variantId) ?? shapeGradientPresets[1]!;
  const hex = baseColorRgb ?? '4472C4';
  if (preset.group === 'light') {
    const c1 = mixHex(hex, 255, 0.72);
    const c2 = mixHex(hex, 255, 0.35);
    const c3 = `#${hex}`;
    return preset.reverseStops
      ? { preset, startColor: c3, midColor: c2, endColor: c1 }
      : { preset, startColor: c1, midColor: c2, endColor: c3 };
  }
  const c1 = `#${hex}`;
  const c2 = mixHex(hex, 0, 0.25);
  const c3 = mixHex(hex, 0, 0.56);
  return preset.reverseStops
    ? { preset, startColor: c3, midColor: c2, endColor: c1 }
    : { preset, startColor: c1, midColor: c2, endColor: c3 };
}

export function gradientSwatchBackground(baseColorRgb: string | undefined, preset: ShapeGradientPreset): string {
  const { startColor, midColor, endColor } = resolveGradientStops(baseColorRgb, preset.id);
  if (preset.kind === 'radial') {
    return `radial-gradient(circle at ${preset.cx ?? '50%'} ${preset.cy ?? '50%'}, ${startColor} 0%, ${midColor} 55%, ${endColor} 100%)`;
  }
  const angle = preset.id.endsWith('right')
    ? '90deg'
    : preset.id.endsWith('left')
      ? '270deg'
      : preset.id.endsWith('up')
        ? '0deg'
        : preset.id.includes('diag-up')
          ? '45deg'
          : preset.id.includes('diag-tr-bl')
            ? '225deg'
            : preset.id.includes('diag-down')
              ? '135deg'
              : '180deg';
  return `linear-gradient(${angle}, ${startColor} 0%, ${midColor} 50%, ${endColor} 100%)`;
}

export interface ShapeTexturePreset {
  readonly id: string;
  readonly label: string;
  readonly baseHex: string;
  readonly accentHex: string;
  readonly highlightHex: string;
  readonly motif: 'weave' | 'stone' | 'wood' | 'drops' | 'paper' | 'cork';
}

export const shapeTexturePresets: readonly ShapeTexturePreset[] = [
  { id: 'papyrus', label: 'Papyrus', baseHex: '#DFC99B', accentHex: '#C5A973', highlightHex: '#EDE0BC', motif: 'weave' },
  { id: 'canvas', label: 'Canvas', baseHex: '#D8CFC0', accentHex: '#BFB29F', highlightHex: '#EAE3D6', motif: 'weave' },
  { id: 'denim', label: 'Denim', baseHex: '#466996', accentHex: '#2F4C73', highlightHex: '#6B8AB3', motif: 'weave' },
  { id: 'woven-mat', label: 'Woven mat', baseHex: '#D1B37C', accentHex: '#9C7842', highlightHex: '#E5CE9E', motif: 'weave' },
  { id: 'water-droplets', label: 'Water droplets', baseHex: '#A7D7E8', accentHex: '#6EB4CE', highlightHex: '#E1F5FB', motif: 'drops' },
  { id: 'paper-bag', label: 'Paper bag', baseHex: '#A67C52', accentHex: '#7A5432', highlightHex: '#C49A6E', motif: 'paper' },
  { id: 'fish-fossil', label: 'Fish fossil', baseHex: '#DFCAA8', accentHex: '#8E6240', highlightHex: '#EFE0C4', motif: 'stone' },
  { id: 'sand', label: 'Sand', baseHex: '#BBA995', accentHex: '#8A7866', highlightHex: '#D6C9B9', motif: 'cork' },
  { id: 'green-marble', label: 'Green marble', baseHex: '#254731', accentHex: '#152C1D', highlightHex: '#4E755B', motif: 'stone' },
  { id: 'white-marble', label: 'White marble', baseHex: '#D9DCE0', accentHex: '#9EA4AE', highlightHex: '#F3F5F7', motif: 'stone' },
  { id: 'brown-marble', label: 'Brown marble', baseHex: '#4C3325', accentHex: '#2C1B12', highlightHex: '#7B5642', motif: 'stone' },
  { id: 'granite', label: 'Granite', baseHex: '#9A9EA4', accentHex: '#5B5F66', highlightHex: '#D4D8DE', motif: 'cork' },
  { id: 'newsprint', label: 'Newsprint', baseHex: '#D5D8DC', accentHex: '#B6BBC2', highlightHex: '#EAECEF', motif: 'paper' },
  { id: 'recycled-paper', label: 'Recycled paper', baseHex: '#D8D3C8', accentHex: '#B5AEA0', highlightHex: '#EBE7DF', motif: 'paper' },
  { id: 'parchment', label: 'Parchment', baseHex: '#F2E7CF', accentHex: '#DCC8A2', highlightHex: '#FAF4E4', motif: 'paper' },
  { id: 'stationery', label: 'Stationery', baseHex: '#EFE3BE', accentHex: '#D2C190', highlightHex: '#F8F0D8', motif: 'paper' },
  { id: 'blue-tissue', label: 'Blue tissue paper', baseHex: '#DCE8F7', accentHex: '#B8CDE8', highlightHex: '#EFF6FF', motif: 'stone' },
  { id: 'pink-tissue', label: 'Pink tissue paper', baseHex: '#E5BFC4', accentHex: '#C998A0', highlightHex: '#F3D8DC', motif: 'paper' },
  { id: 'purple-mesh', label: 'Purple mesh', baseHex: '#4A186E', accentHex: '#2C0A46', highlightHex: '#7A3BA6', motif: 'weave' },
  { id: 'bouquet', label: 'Bouquet', baseHex: '#D8E0EB', accentHex: '#A7B8CF', highlightHex: '#EEF3FA', motif: 'drops' },
  { id: 'cork', label: 'Cork', baseHex: '#BA8B57', accentHex: '#7F562D', highlightHex: '#D6AC7B', motif: 'cork' },
  { id: 'walnut', label: 'Walnut', baseHex: '#4A3122', accentHex: '#2D1A10', highlightHex: '#694A37', motif: 'wood' },
  { id: 'oak', label: 'Oak', baseHex: '#C58E58', accentHex: '#935F31', highlightHex: '#DCAA76', motif: 'wood' },
  { id: 'medium-wood', label: 'Medium wood', baseHex: '#8E5B32', accentHex: '#593317', highlightHex: '#B07B4E', motif: 'wood' },
];

export function textureSwatchBackground(preset: ShapeTexturePreset): string {
  switch (preset.motif) {
    case 'weave':
      return `repeating-linear-gradient(0deg, ${preset.accentHex} 0 2px, transparent 2px 6px), repeating-linear-gradient(90deg, ${preset.highlightHex} 0 2px, ${preset.baseHex} 2px 6px)`;
    case 'wood':
      return `repeating-linear-gradient(2deg, ${preset.baseHex} 0 5px, ${preset.accentHex} 5px 7px, ${preset.highlightHex} 7px 11px)`;
    case 'stone':
      return `radial-gradient(circle at 28% 32%, ${preset.highlightHex} 0%, transparent 48%), radial-gradient(circle at 75% 70%, ${preset.accentHex} 0%, transparent 52%), ${preset.baseHex}`;
    case 'drops':
      return `radial-gradient(circle at 30% 30%, ${preset.highlightHex} 0 3px, ${preset.accentHex} 4px, transparent 6px), radial-gradient(circle at 72% 68%, ${preset.highlightHex} 0 4px, ${preset.accentHex} 5px, transparent 7px), ${preset.baseHex}`;
    case 'cork':
      return `radial-gradient(${preset.accentHex} 1px, transparent 1.5px), radial-gradient(${preset.highlightHex} 1px, ${preset.baseHex} 1.5px)`;
    default:
      return `linear-gradient(135deg, ${preset.highlightHex} 0%, ${preset.baseHex} 55%, ${preset.accentHex} 100%)`;
  }
}
