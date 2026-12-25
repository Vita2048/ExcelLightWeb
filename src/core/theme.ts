import type { CellBorder, CellStyle, SheetDocument, WorkbookDocument } from './workbook';

/** ECMA-376 §20.1.6.2 12-slot workbook theme color scheme order. */
export const themeColorSlots = [
  'lt1',
  'dk1',
  'lt2',
  'dk2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const;

export type ThemeColorSlot = (typeof themeColorSlots)[number];

export interface ThemeColorRef {
  readonly slot: ThemeColorSlot;
  /** OOXML HLS luminance tint in [-1, 1]; omitted or 0 means untinted base slot color. */
  readonly tint?: number;
}

export type ThemeFontScheme = 'major' | 'minor';

export type ThemeEffectPreset =
  | 'office'
  | 'office2007'
  | 'subtle'
  | 'bandedEdges'
  | 'smokeyGlass'
  | 'glowEdge'
  | 'grungeTexture'
  | 'frostedGlass'
  | 'topShadow'
  | 'inset'
  | 'milkGlass'
  | 'riblet'
  | 'reflection'
  | 'extremeShadow'
  | 'glossy';

export interface WorkbookThemeColors {
  readonly name: string;
  readonly lt1: string;
  readonly dk1: string;
  readonly lt2: string;
  readonly dk2: string;
  readonly accent1: string;
  readonly accent2: string;
  readonly accent3: string;
  readonly accent4: string;
  readonly accent5: string;
  readonly accent6: string;
  readonly hlink: string;
  readonly folHlink: string;
}

export interface WorkbookThemeFonts {
  readonly name: string;
  readonly major: string;
  readonly minor: string;
}

export interface WorkbookTheme {
  readonly name: string;
  readonly colors: WorkbookThemeColors;
  readonly fonts: WorkbookThemeFonts;
  readonly effects: ThemeEffectPreset;
  readonly effectsName?: string;
}

export interface ThemeEffectPresetSpec {
  readonly id: ThemeEffectPreset;
  readonly label: string;
  readonly description: string;
}

export const builtInEffectPresets: readonly ThemeEffectPresetSpec[] = Object.freeze([
  { id: 'office', label: 'Office', description: 'Balanced shadows and crisp borders' },
  { id: 'office2007', label: 'Office 2007–2010', description: 'Soft gradient shading and light shadows' },
  { id: 'subtle', label: 'Subtle Solids', description: 'Flat fills with hairline outlines' },
  { id: 'bandedEdges', label: 'Banded Edges', description: 'Solid fills with beveled dark edges' },
  { id: 'smokeyGlass', label: 'Smokey Glass', description: 'Smoky gradient with soft drop shadow' },
  { id: 'glowEdge', label: 'Glow Edge', description: 'Soft outer glow with crisp inner rim' },
  { id: 'grungeTexture', label: 'Grunge Texture', description: 'Textured surface with rough speckling' },
  { id: 'frostedGlass', label: 'Frosted Glass', description: 'Translucent matte bevel with bright edge' },
  { id: 'topShadow', label: 'Top Shadow', description: 'Soft overhead shadow above the shape' },
  { id: 'inset', label: 'Inset', description: 'Recessed surfaces with inner shading' },
  { id: 'milkGlass', label: 'Milk Glass', description: 'Translucent matte finish with bright sheen' },
  { id: 'riblet', label: 'Riblet', description: 'Deeply framed bevel with dark inner border' },
  { id: 'reflection', label: 'Reflection', description: 'Crisp glossy surface with lower reflection' },
  { id: 'extremeShadow', label: 'Extreme Shadow', description: 'Deep dramatic drop shadow' },
  { id: 'glossy', label: 'Glossy', description: 'Reflective highlights with bright edges' },
]);

export const builtInColorPalettes: readonly WorkbookThemeColors[] = Object.freeze([
  {
    name: 'Office',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E8E8E8', dk2: '0E2841',
    accent1: '156082', accent2: 'E97132', accent3: '196B24', accent4: '0F9ED5',
    accent5: 'A02B93', accent6: '4EA72E', hlink: '467886', folHlink: '96607D',
  },
  {
    name: 'Office 2013–2022',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '44546A',
    accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000',
    accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72',
  },
  {
    name: 'Grayscale',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'EEEEEE', dk2: '333333',
    accent1: '5F5F5F', accent2: '919191', accent3: 'B2B2B2', accent4: '7F7F7F',
    accent5: 'D4D4D4', accent6: '4D4D4D', hlink: '666666', folHlink: '999999',
  },
  {
    name: 'Blue Warm',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'EEECE1', dk2: '1F497D',
    accent1: '4A66AC', accent2: '629DD1', accent3: '297FD5', accent4: '7F8FA9',
    accent5: '5AA2AE', accent6: '9D90A0', hlink: '4B6A9C', folHlink: '7C608F',
  },
  {
    name: 'Blue',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E8EEF5', dk2: '1B365D',
    accent1: '0F6FC6', accent2: '009DD9', accent3: '0BD0D9', accent4: '10CF9B',
    accent5: '7CCA62', accent6: 'A5C249', hlink: '0563C1', folHlink: '6D58A8',
  },
  {
    name: 'Green',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'EDF2EA', dk2: '2D4A2B',
    accent1: '549E39', accent2: '8AB833', accent3: 'C0CF3A', accent4: '029676',
    accent5: '4AB5C4', accent6: '0989B1', hlink: '2E7D32', folHlink: '6A6E4E',
  },
  {
    name: 'Green Yellow',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'F2F4E6', dk2: '3D4B28',
    accent1: '99CB38', accent2: '63A537', accent3: '37A76F', accent4: '44C1A3',
    accent5: '4EB3CF', accent6: '51C3F9', hlink: '4A7C2C', folHlink: '7B6B3A',
  },
  {
    name: 'Marquee',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'F4ECED', dk2: '4A1E2C',
    accent1: 'AD1F3E', accent2: 'F35B3F', accent3: 'FF9E1B', accent4: 'D9A404',
    accent5: '6E2585', accent6: '2F6690', hlink: 'A02B48', folHlink: '704264',
  },
  {
    name: 'Orange Red',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'F7ECE6', dk2: '4F2316',
    accent1: 'E84C22', accent2: 'F28E2B', accent3: 'F9B938', accent4: 'C72C41',
    accent5: '8C2F39', accent6: '466365', hlink: 'C0401A', folHlink: '854C4C',
  },
  {
    name: 'Slipstream',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E5EFF5', dk2: '212745',
    accent1: '4E67C8', accent2: '5ECCF3', accent3: 'A7EA52', accent4: '5DCEAF',
    accent5: 'FF8021', accent6: 'F14124', hlink: '3952B0', folHlink: '7D4F9B',
  },
  {
    name: 'Violet',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'F0ECF5', dk2: '372459',
    accent1: '7A4D9B', accent2: '9B5DE5', accent3: 'C77DFF', accent4: '4361EE',
    accent5: '4CC9F0', accent6: 'F72585', hlink: '6A3F8F', folHlink: 'A34A7E',
  },
  {
    name: 'Warm',
    lt1: 'FFFFFF', dk1: '000000', lt2: 'F5EFE6', dk2: '4A3520',
    accent1: 'B85D19', accent2: 'D99A26', accent3: '7E6F4E', accent4: '5B6D38',
    accent5: 'A84632', accent6: '6B4C6E', hlink: '9C4F16', folHlink: '6E4D5D',
  },
]);

export const builtInFontPairs: readonly WorkbookThemeFonts[] = Object.freeze([
  { name: 'Office', major: 'Aptos Display', minor: 'Aptos Narrow' },
  { name: 'Office 2013–2022', major: 'Calibri Light', minor: 'Calibri' },
  { name: 'Arial', major: 'Arial', minor: 'Arial' },
  { name: 'Calibri', major: 'Calibri', minor: 'Calibri' },
  { name: 'Cambria', major: 'Cambria', minor: 'Cambria' },
  { name: 'Consolas', major: 'Consolas', minor: 'Consolas' },
  { name: 'Corbel', major: 'Corbel', minor: 'Corbel' },
  { name: 'Georgia', major: 'Georgia', minor: 'Georgia' },
  { name: 'Segoe UI', major: 'Segoe UI Semibold', minor: 'Segoe UI' },
  { name: 'Tahoma', major: 'Tahoma', minor: 'Tahoma' },
  { name: 'Times New Roman', major: 'Times New Roman', minor: 'Times New Roman' },
  { name: 'Trebuchet MS', major: 'Trebuchet MS', minor: 'Trebuchet MS' },
]);

export const defaultWorkbookTheme: WorkbookTheme = Object.freeze({
  name: 'Office 2013–2022',
  colors: builtInColorPalettes[1]!,
  fonts: builtInFontPairs[1]!,
  effects: 'office',
  effectsName: 'Office',
});

function makeTheme(
  name: string,
  colors: Omit<WorkbookThemeColors, 'name'>,
  major: string,
  minor: string,
  effects: ThemeEffectPreset = 'office',
): WorkbookTheme {
  const effectsName = builtInEffectPresets.find(p => p.id === effects)?.label ?? 'Office';
  return {
    name,
    colors: { name, ...colors },
    fonts: { name, major, minor },
    effects,
    effectsName,
  };
}

export const builtInThemes: readonly WorkbookTheme[] = Object.freeze([
  { name: 'Office', colors: builtInColorPalettes[0]!, fonts: builtInFontPairs[0]!, effects: 'office', effectsName: 'Office' },
  { name: 'Office 2013–2022', colors: builtInColorPalettes[1]!, fonts: builtInFontPairs[1]!, effects: 'office', effectsName: 'Office' },
  makeTheme('Facet', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'EFEFEF', dk2: '2C3C43',
    accent1: '90C226', accent2: '54A021', accent3: 'E6B91E', accent4: 'E76618',
    accent5: 'C42F1A', accent6: '918655', hlink: '99CA3C', folHlink: 'B9D181',
  }, 'Trebuchet MS', 'Trebuchet MS', 'subtle'),
  makeTheme('Gallery', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '5A5A5A',
    accent1: 'E13E7B', accent2: 'E1753E', accent3: 'D59B1B', accent4: '95B633',
    accent5: '2FA687', accent6: '3B89C9', hlink: 'A02B59', folHlink: '7A5C6A',
  }, 'Gill Sans MT', 'Gill Sans MT', 'glossy'),
  makeTheme('Integral', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '335B74',
    accent1: '1CADE4', accent2: '2683C6', accent3: '27CED7', accent4: '42BA97',
    accent5: '3E8853', accent6: '62A39F', hlink: '28A0CC', folHlink: '66B8CE',
  }, 'Tw Cen MT', 'Tw Cen MT', 'bandedEdges'),
  makeTheme('Ion', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '242852',
    accent1: 'B01513', accent2: 'EA6312', accent3: 'E6B729', accent4: '6AAC90',
    accent5: '54849A', accent6: '9E5E9B', hlink: '29A5E8', folHlink: '6A8CA2',
  }, 'Century Gothic', 'Century Gothic', 'extremeShadow'),
  makeTheme('Ion Boardroom', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '4E2C5E',
    accent1: 'B31166', accent2: 'E32D91', accent3: 'C830CC', accent4: '4EA6DC',
    accent5: '4775E7', accent6: '8971E1', hlink: 'C0398F', folHlink: '7D599E',
  }, 'Century Gothic', 'Century Gothic', 'smokeyGlass'),
  makeTheme('Organic', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'DFDCB7', dk2: '212745',
    accent1: '83992A', accent2: '3C9770', accent3: '44709D', accent4: 'A23C33',
    accent5: 'D97828', accent6: 'DEB340', hlink: '5C8A28', folHlink: '8B7743',
  }, 'Garamond', 'Garamond', 'office2007'),
  makeTheme('Retrospect', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '637052',
    accent1: 'E48312', accent2: 'BD582C', accent3: '865640', accent4: '9B8357',
    accent5: 'C2BC80', accent6: '94A088', hlink: 'C66C14', folHlink: '8B6D4E',
  }, 'Calibri Light', 'Calibri', 'inset'),
  makeTheme('Slice', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '2C3E50',
    accent1: '0563C1', accent2: '158FD8', accent3: '00A7D0', accent4: '00C6B2',
    accent5: '57D388', accent6: 'A5D661', hlink: '0563C1', folHlink: '5F749B',
  }, 'Century Gothic', 'Century Gothic', 'glowEdge'),
  makeTheme('Wisp', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'F3F2E8', dk2: '4A6048',
    accent1: 'A5B592', accent2: 'F3A447', accent3: 'E7BC29', accent4: 'D092A7',
    accent5: '9C85C0', accent6: '809EC2', hlink: '7C9168', folHlink: '8F81A2',
  }, 'Century Gothic', 'Century Gothic', 'milkGlass'),
  makeTheme('Banded', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '204B7A',
    accent1: '009DD9', accent2: '0BD0D9', accent3: '10CF9B', accent4: '7CCA62',
    accent5: 'A5C249', accent6: '0F6FC6', hlink: '0084B8', folHlink: '527AA3',
  }, 'Corbel', 'Corbel', 'bandedEdges'),
  makeTheme('Basis', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '595959',
    accent1: 'A6B727', accent2: 'F59E0B', accent3: '418AB3', accent4: 'DF5327',
    accent5: 'FE9E00', accent6: '86B828', hlink: '7A8A1F', folHlink: '6B7280',
  }, 'Corbel', 'Corbel', 'subtle'),
  makeTheme('Berlin', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '9D360E',
    accent1: 'F09415', accent2: 'C1B56B', accent3: '4BAF73', accent4: '5AA6C0',
    accent5: 'D17DF9', accent6: 'FA7E5C', hlink: 'FFAE3E', folHlink: 'FCC77E',
  }, 'Trebuchet MS', 'Trebuchet MS', 'office2007'),
  makeTheme('Circuit', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '1F4E5F',
    accent1: '97C447', accent2: '5E9E3E', accent3: '3A928C', accent4: '437C9B',
    accent5: '7E6FA8', accent6: 'A86E5C', hlink: '2C7B99', folHlink: '6E7E85',
  }, 'Tw Cen MT', 'Tw Cen MT', 'riblet'),
  makeTheme('Damask', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '1E3A5F',
    accent1: '1B5E8A', accent2: '4B95B8', accent3: '7AA88C', accent4: 'D29D54',
    accent5: 'C1694F', accent6: '7D5B7A', hlink: '1B5E8A', folHlink: '5C6F84',
  }, 'Constantia', 'Constantia', 'frostedGlass'),
  makeTheme('Dividend', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '4C1C34',
    accent1: '9E2A5B', accent2: '5B5D7A', accent3: '3D8A8A', accent4: 'D49A2A',
    accent5: '7D5A7E', accent6: 'B05848', hlink: '8E2450', folHlink: '6F4D66',
  }, 'Gill Sans MT', 'Gill Sans MT', 'topShadow'),
  makeTheme('Droplet', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '283D56',
    accent1: '3695D9', accent2: '5BB5D5', accent3: '78C4A0', accent4: '9B97D1',
    accent5: 'E3925B', accent6: '7A8EA1', hlink: '2B7BB5', folHlink: '5A738E',
  }, 'Candara', 'Candara', 'glossy'),
  makeTheme('Frame', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '4F4F4F',
    accent1: '7A7A7A', accent2: 'B0413E', accent3: '4C7C9B', accent4: '689F59',
    accent5: 'C9963A', accent6: '83679B', hlink: '4C7C9B', folHlink: '6E6E6E',
  }, 'Corbel', 'Corbel', 'inset'),
  makeTheme('Main Event', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '3D3D3D',
    accent1: 'A82424', accent2: 'D6602A', accent3: 'E6A82E', accent4: '568A52',
    accent5: '3D6D99', accent6: '6E5278', hlink: 'A82424', folHlink: '755252',
  }, 'Impact', 'Calibri', 'extremeShadow'),
  makeTheme('Mesh', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '2E343A',
    accent1: '78909C', accent2: '4DB6AC', accent3: '90A4AE', accent4: 'FFB74D',
    accent5: '7986CB', accent6: 'A1887F', hlink: '546E7A', folHlink: '607D8B',
  }, 'Calibri Light', 'Calibri', 'grungeTexture'),
  makeTheme('Metropolitan', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '2A4A5A',
    accent1: '26A0B8', accent2: '5AB89C', accent3: '7890C4', accent4: 'D99A4E',
    accent5: 'C76E82', accent6: '7A8FA0', hlink: '1F8A9E', folHlink: '5A7D8A',
  }, 'Calibri Light', 'Calibri', 'reflection'),
  makeTheme('Parallax', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '3B3F46',
    accent1: '5B7C99', accent2: '8AA1B4', accent3: '6A9E7E', accent4: 'D1A054',
    accent5: 'B06A6A', accent6: '7D7094', hlink: '47657F', folHlink: '69747E',
  }, 'Corbel', 'Corbel', 'frostedGlass'),
  makeTheme('Parcel', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '4A5A4A',
    accent1: '6B8E78', accent2: '9EB088', accent3: 'C4A468', accent4: '7890A8',
    accent5: 'A87878', accent6: '8E7E9C', hlink: '557561', folHlink: '6E786E',
  }, 'Segoe UI', 'Segoe UI', 'subtle'),
  makeTheme('Savon', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '2D6070',
    accent1: '35A7BA', accent2: '66C2B5', accent3: '85A9D0', accent4: 'E0A458',
    accent5: 'D47E6B', accent6: '9382B5', hlink: '2A8898', folHlink: '5A7C88',
  }, 'Segoe UI', 'Segoe UI', 'milkGlass'),
  makeTheme('Slate', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '2F3640',
    accent1: '6D5C4D', accent2: '9C8973', accent3: '5D7A7E', accent4: '8E9A7E',
    accent5: 'B87D5B', accent6: '6E6C7A', hlink: '5B4D40', folHlink: '6A625B',
  }, 'Georgia', 'Georgia', 'topShadow'),
  makeTheme('Vapor Trail', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '122A3A',
    accent1: '00B4D8', accent2: '48CAE4', accent3: '90E0EF', accent4: '0096C7',
    accent5: 'F4A261', accent6: 'E76F51', hlink: '0077B6', folHlink: '4A7C99',
  }, 'Century Gothic', 'Century Gothic', 'glowEdge'),
  makeTheme('View', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'E7E6E6', dk2: '343A40',
    accent1: '5A626A', accent2: '4A90B8', accent3: '6FA37A', accent4: 'D4A056',
    accent5: 'B86B5E', accent6: '83749E', hlink: '3D7699', folHlink: '616A72',
  }, 'Segoe UI', 'Segoe UI', 'office'),
  makeTheme('Wood Type', {
    lt1: 'FFFFFF', dk1: '000000', lt2: 'EFE6DC', dk2: '5A3A28',
    accent1: '9E4A2C', accent2: 'C87A3C', accent3: 'D8A85A', accent4: '6E7D5A',
    accent5: '4E6E78', accent6: '7A5A6A', hlink: '853E24', folHlink: '755C4C',
  }, 'Rockwell', 'Rockwell', 'grungeTexture'),
]);

export function isThemeColorSlot(value: unknown): value is ThemeColorSlot {
  return typeof value === 'string' && (themeColorSlots as readonly string[]).includes(value);
}

export function isThemeFontScheme(value: unknown): value is ThemeFontScheme {
  return value === 'major' || value === 'minor';
}

export function isThemeEffectPreset(value: unknown): value is ThemeEffectPreset {
  return builtInEffectPresets.some(p => p.id === value);
}

export function themeColorSlotToIndex(slot: ThemeColorSlot): number {
  return themeColorSlots.indexOf(slot);
}

export function themeColorIndexToSlot(index: number): ThemeColorSlot | undefined {
  return index >= 0 && index < themeColorSlots.length ? themeColorSlots[index] : undefined;
}

function hueToRgb(p: number, q: number, tInput: number): number {
  let t = tInput;
  if (t < 0) t += 1;
  if (t > 1) t -= 1;
  if (t < 1 / 6) return p + (q - p) * 6 * t;
  if (t < 1 / 2) return q;
  if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
  return p;
}

/** Applies an OOXML HLS luminance tint (-1..1) to a 6-digit uppercase RGB hex string. */
export function applyThemeTint(hex: string, tint: number): string {
  const clean = hex.replace(/^#/u, '').toUpperCase();
  if (!/^[0-9A-F]{6}$/u.test(clean) || !Number.isFinite(tint) || tint === 0) return clean;
  const r = Number.parseInt(clean.slice(0, 2), 16) / 255;
  const g = Number.parseInt(clean.slice(2, 4), 16) / 255;
  const b = Number.parseInt(clean.slice(4, 6), 16) / 255;

  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;

  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
    else if (max === g) h = (b - r) / d + 2;
    else h = (r - g) / d + 4;
    h /= 6;
  }

  const clampedTint = Math.max(-1, Math.min(1, tint));
  l = clampedTint < 0 ? l * (1 + clampedTint) : l * (1 - clampedTint) + clampedTint;
  l = Math.max(0, Math.min(1, l));

  let nr: number;
  let ng: number;
  let nb: number;
  if (s === 0) {
    nr = l;
    ng = l;
    nb = l;
  } else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    nr = hueToRgb(p, q, h + 1 / 3);
    ng = hueToRgb(p, q, h);
    nb = hueToRgb(p, q, h - 1 / 3);
  }

  const toHex = (value: number) => Math.round(value * 255).toString(16).toUpperCase().padStart(2, '0');
  return `${toHex(nr)}${toHex(ng)}${toHex(nb)}`;
}

export function resolveWorkbookTheme(theme?: WorkbookTheme): WorkbookTheme {
  return theme ?? defaultWorkbookTheme;
}

export function themeColorArray(theme?: WorkbookTheme): readonly string[] {
  const c = resolveWorkbookTheme(theme).colors;
  return [
    c.lt1, c.dk1, c.lt2, c.dk2,
    c.accent1, c.accent2, c.accent3, c.accent4,
    c.accent5, c.accent6, c.hlink, c.folHlink,
  ];
}

export function themeAccentPalette(theme?: WorkbookTheme): readonly string[] {
  const c = resolveWorkbookTheme(theme).colors;
  return [c.accent1, c.accent2, c.accent3, c.accent4, c.accent5, c.accent6];
}

export function resolveThemeColor(ref: ThemeColorRef, theme?: WorkbookTheme): string {
  const base = resolveWorkbookTheme(theme).colors[ref.slot];
  return ref.tint !== undefined && ref.tint !== 0 ? applyThemeTint(base, ref.tint) : base;
}

export function resolveThemeFont(scheme: ThemeFontScheme, theme?: WorkbookTheme): string {
  const fonts = resolveWorkbookTheme(theme).fonts;
  return scheme === 'major' ? fonts.major : fonts.minor;
}

function rethemeBorder(border: CellBorder | undefined, theme: WorkbookTheme): CellBorder | undefined {
  if (!border || !border.colorTheme) return border;
  const rgb = resolveThemeColor(border.colorTheme, theme);
  if (border.rgb === rgb) return border;
  return { ...border, rgb };
}

function rethemeCellStyle(style: CellStyle | undefined, theme: WorkbookTheme): CellStyle | undefined {
  if (!style) return style;
  let changed = false;
  let nextTextRgb = style.textRgb;
  let nextFillRgb = style.fillRgb;
  let nextFontFamily = style.fontFamily;
  let nextFillDetails = style.fillDetails;
  let nextBorderDetails = style.borderDetails;

  if (style.textTheme) {
    const resolved = resolveThemeColor(style.textTheme, theme);
    if (resolved !== style.textRgb) {
      nextTextRgb = resolved;
      changed = true;
    }
  }
  if (style.fillTheme) {
    const resolved = resolveThemeColor(style.fillTheme, theme);
    if (resolved !== style.fillRgb) {
      nextFillRgb = resolved;
      changed = true;
    }
    if (style.fillDetails?.patternRgb !== undefined && style.fillDetails.patternRgb !== resolved) {
      nextFillDetails = { ...style.fillDetails, patternRgb: resolved };
      changed = true;
    }
  }
  if (style.fontScheme) {
    const resolved = resolveThemeFont(style.fontScheme, theme);
    if (resolved !== style.fontFamily) {
      nextFontFamily = resolved;
      changed = true;
    }
  }
  if (style.borderDetails) {
    let borderChanged = false;
    const updated: Record<string, CellBorder> = {};
    for (const [edge, edgeVal] of Object.entries(style.borderDetails)) {
      if (!edgeVal) continue;
      const re = rethemeBorder(edgeVal, theme);
      if (re !== edgeVal) borderChanged = true;
      if (re) updated[edge] = re;
    }
    if (borderChanged) {
      nextBorderDetails = updated;
      changed = true;
    }
  }

  if (!changed) return style;
  return {
    ...style,
    ...(nextTextRgb !== undefined ? { textRgb: nextTextRgb } : {}),
    ...(nextFillRgb !== undefined ? { fillRgb: nextFillRgb } : {}),
    ...(nextFontFamily !== undefined ? { fontFamily: nextFontFamily } : {}),
    ...(nextFillDetails !== undefined ? { fillDetails: nextFillDetails } : {}),
    ...(nextBorderDetails !== undefined ? { borderDetails: nextBorderDetails } : {}),
  };
}

function rethemeSheet(sheet: SheetDocument, theme: WorkbookTheme): SheetDocument {
  let cellsChanged = false;
  const cells = sheet.cells.map(cell => {
    let cellChanged = false;
    const nextStyle = rethemeCellStyle(cell.style, theme);
    if (nextStyle !== cell.style) cellChanged = true;

    let nextRuns = cell.richText;
    if (cell.richText && cell.richText.length > 0) {
      let runsChanged = false;
      const mapped = cell.richText.map(run => {
        if (!run.style) return run;
        const textRgb = run.style.textTheme ? resolveThemeColor(run.style.textTheme, theme) : run.style.textRgb;
        const fontFamily = run.style.fontScheme ? resolveThemeFont(run.style.fontScheme, theme) : run.style.fontFamily;
        if (textRgb === run.style.textRgb && fontFamily === run.style.fontFamily) return run;
        runsChanged = true;
        return {
          ...run,
          style: {
            ...run.style,
            ...(textRgb !== undefined ? { textRgb } : {}),
            ...(fontFamily !== undefined ? { fontFamily } : {}),
          },
        };
      });
      if (runsChanged) {
        nextRuns = mapped;
        cellChanged = true;
      }
    }

    if (!cellChanged) return cell;
    cellsChanged = true;
    return {
      ...cell,
      ...(nextStyle !== undefined ? { style: nextStyle } : {}),
      ...(nextRuns !== undefined ? { richText: nextRuns } : {}),
    };
  });

  let rowsChanged = false;
  const rows = sheet.rows.map(row => {
    const nextStyle = rethemeCellStyle(row.style, theme);
    if (nextStyle === row.style || nextStyle === undefined) return row;
    rowsChanged = true;
    return { ...row, style: nextStyle };
  });

  let colsChanged = false;
  const columns = sheet.columns.map(col => {
    const nextStyle = rethemeCellStyle(col.style, theme);
    if (nextStyle === col.style || nextStyle === undefined) return col;
    colsChanged = true;
    return { ...col, style: nextStyle };
  });

  let cfChanged = false;
  const conditionalFormats = sheet.conditionalFormats?.map(rule => {
    if (!('format' in rule) || !rule.format) return rule;
    const nextStyle = rethemeCellStyle(rule.format, theme);
    if (nextStyle === rule.format || nextStyle === undefined) return rule;
    cfChanged = true;
    return { ...rule, format: nextStyle };
  });

  if (!cellsChanged && !rowsChanged && !colsChanged && !cfChanged) return sheet;
  return {
    ...sheet,
    ...(cellsChanged ? { cells } : {}),
    ...(rowsChanged ? { rows } : {}),
    ...(colsChanged ? { columns } : {}),
    ...(cfChanged && conditionalFormats ? { conditionalFormats } : {}),
  };
}

/**
 * Re-resolves all semantic theme color/font references across the workbook document
 * when the active `WorkbookTheme` changes. Non-theme explicit RGB/font overrides are untouched.
 */
export function rethemeWorkbookDocument(
  document: WorkbookDocument,
  nextTheme: WorkbookTheme,
): WorkbookDocument {
  let sheetsChanged = false;
  const sheets = document.sheets.map(sheet => {
    const updated = rethemeSheet(sheet, nextTheme);
    if (updated !== sheet) sheetsChanged = true;
    return updated;
  });

  let drawingsChanged = false;
  const drawings = document.drawings?.map(drawing => {
    if (drawing.kind === 'shape') {
      let changed = false;
      let fill = drawing.fill;
      let outline = drawing.outline;
      let textStyle = drawing.textStyle;

      if (fill?.colorTheme) {
        const rgb = resolveThemeColor(fill.colorTheme, nextTheme);
        if (rgb !== fill.colorRgb) {
          fill = { ...fill, colorRgb: rgb };
          changed = true;
        }
      }
      if (outline?.colorTheme) {
        const rgb = resolveThemeColor(outline.colorTheme, nextTheme);
        if (rgb !== outline.colorRgb) {
          outline = { ...outline, colorRgb: rgb };
          changed = true;
        }
      }
      if (textStyle?.colorTheme) {
        const rgb = resolveThemeColor(textStyle.colorTheme, nextTheme);
        if (rgb !== textStyle.colorRgb) {
          textStyle = { ...textStyle, colorRgb: rgb };
          changed = true;
        }
      }
      if (!changed) return drawing;
      drawingsChanged = true;
      return { ...drawing, ...(fill && { fill }), ...(outline && { outline }), ...(textStyle && { textStyle }) };
    }
    if (drawing.kind === 'connector' && drawing.outline?.colorTheme) {
      const rgb = resolveThemeColor(drawing.outline.colorTheme, nextTheme);
      if (rgb !== drawing.outline.colorRgb) {
        drawingsChanged = true;
        return { ...drawing, outline: { ...drawing.outline, colorRgb: rgb } };
      }
    }
    return drawing;
  });

  return {
    ...document,
    theme: nextTheme,
    ...(sheetsChanged ? { sheets } : {}),
    ...(drawingsChanged && drawings ? { drawings } : {}),
  };
}
