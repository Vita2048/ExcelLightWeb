import type { Element } from '@xmldom/xmldom';
import { applyThemeTint, themeColorIndexToSlot, type ThemeColorRef } from '../../core/theme';
import { attr, childElements, firstChild, isTruthyAttribute, parseXmlPart } from './xlsx-xml';

/** Standard Office theme colors (lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink). */
export const defaultOfficeThemeColors: readonly string[] = Object.freeze([
  'FFFFFF', // 0: lt1
  '000000', // 1: dk1
  'E7E6E6', // 2: lt2
  '44546A', // 3: dk2
  '4472C4', // 4: accent1
  'ED7D31', // 5: accent2
  'A5A5A5', // 6: accent3
  'FFC000', // 7: accent4
  '5B9BD5', // 8: accent5
  '70AD47', // 9: accent6
  '0563C1', // 10: hlink
  '954F72', // 11: folHlink
]);

const themeSlotNames: readonly string[] = [
  'lt1', 'dk1', 'lt2', 'dk2',
  'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
  'hlink', 'folHlink',
];

/** ECMA-376 §18.8.27 standard 64-entry indexed color table (indices 0..63). */
export const ooxmlIndexedColors: readonly string[] = Object.freeze([
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
]);

function parseRgbHex(value: string | undefined): string | undefined {
  if (!value) return undefined;
  const match = /^(?:[0-9a-fA-F]{2})?([0-9a-fA-F]{6})$/u.exec(value.trim());
  return match?.[1]?.toUpperCase();
}

/** Applies an OOXML HLS luminance tint (-1..1) to a 6-digit RGB hex string. */
export function applyOoxmlTint(hex: string, tint: number): string {
  return applyThemeTint(hex, tint);
}

export function readThemeColors(themeBytes: Uint8Array | undefined): readonly string[] {
  if (!themeBytes) return defaultOfficeThemeColors;
  let root: Element;
  try {
    root = parseXmlPart(themeBytes, 'The XLSX theme part').root;
  } catch {
    return defaultOfficeThemeColors;
  }
  const themeElements = firstChild(root, 'themeElements');
  const clrScheme = themeElements ? firstChild(themeElements, 'clrScheme') : undefined;
  if (!clrScheme) return defaultOfficeThemeColors;

  return themeSlotNames.map((slotName, index) => {
    const fallback = defaultOfficeThemeColors[index]!;
    const slotEl = firstChild(clrScheme, slotName);
    if (!slotEl) return fallback;
    const srgb = parseRgbHex(attr(firstChild(slotEl, 'srgbClr'), 'val'));
    if (srgb) return srgb;
    const sys = parseRgbHex(attr(firstChild(slotEl, 'sysClr'), 'lastClr'));
    return sys ?? fallback;
  });
}

export function readCustomIndexedColors(stylesRoot: Element): readonly string[] | undefined {
  const colorsEl = firstChild(stylesRoot, 'colors');
  const indexedEl = colorsEl ? firstChild(colorsEl, 'indexedColors') : undefined;
  if (!indexedEl) return undefined;
  const entries = childElements(indexedEl, 'rgbColor').map((el, idx) =>
    parseRgbHex(attr(el, 'rgb')) ?? ooxmlIndexedColors[idx] ?? '000000');
  return entries.length > 0 ? entries : undefined;
}

export type OoxmlColorResult = { readonly rgb: string; readonly themeRef?: ThemeColorRef } | 'default' | 'loss';

export function resolveOoxmlColor(
  element: Element | undefined,
  themeColors: readonly string[] = defaultOfficeThemeColors,
  options?: {
    readonly defaultTheme?: boolean;
    readonly indexedPalette?: readonly string[];
  },
): OoxmlColorResult {
  if (!element) return 'default';
  const rgbAttr = attr(element, 'rgb');
  if (rgbAttr !== undefined) {
    const parsed = parseRgbHex(rgbAttr);
    return parsed ? { rgb: parsed } : 'loss';
  }
  if (isTruthyAttribute(element, 'auto')) return 'default';

  const themeAttr = attr(element, 'theme');
  if (themeAttr !== undefined) {
    const idx = Number(themeAttr);
    if (!Number.isInteger(idx) || idx < 0 || idx >= themeColors.length) return 'loss';
    const tintAttr = attr(element, 'tint');
    const tint = tintAttr !== undefined ? Number(tintAttr) : 0;
    if (options?.defaultTheme && idx === 1 && (!Number.isFinite(tint) || tint === 0)) {
      return 'default';
    }
    const base = themeColors[idx]!;
    const slot = themeColorIndexToSlot(idx);
    const themeRef: ThemeColorRef | undefined = slot
      ? (Number.isFinite(tint) && tint !== 0 ? { slot, tint } : { slot })
      : undefined;
    return {
      rgb: Number.isFinite(tint) && tint !== 0 ? applyOoxmlTint(base, tint) : base,
      ...(themeRef ? { themeRef } : {}),
    };
  }

  const indexedAttr = attr(element, 'indexed');
  if (indexedAttr !== undefined) {
    const idx = Number(indexedAttr);
    if (idx === 64 || idx === 65 || idx === 81) return 'default';
    if (Number.isInteger(idx) && idx >= 0) {
      const custom = options?.indexedPalette && idx < options.indexedPalette.length ? options.indexedPalette[idx] : undefined;
      const standard = idx < ooxmlIndexedColors.length ? ooxmlIndexedColors[idx] : undefined;
      const rgb = custom ?? standard;
      return rgb ? { rgb } : 'loss';
    }
    return 'loss';
  }

  return 'default';
}
