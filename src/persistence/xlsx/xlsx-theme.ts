import {
  builtInColorPalettes,
  builtInEffectPresets,
  builtInFontPairs,
  defaultWorkbookTheme,
  themeColorSlots,
  type ThemeEffectPreset,
  type WorkbookTheme,
  type WorkbookThemeColors,
} from '../../core/theme';
import { attr, escapeAttribute, firstChild, parseXmlPart } from './xlsx-xml';

export const themeRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';
export const themeContentType = 'application/vnd.openxmlformats-officedocument.theme+xml';

const drawingMlNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/main';

function parseRgbHex(value: string | undefined): string | undefined {
  if (!value) return undefined;
  const match = /^(?:[0-9a-fA-F]{2})?([0-9a-fA-F]{6})$/u.exec(value.trim());
  return match?.[1]?.toUpperCase();
}

function mapFmtSchemeNameToPreset(name: string | undefined): ThemeEffectPreset {
  const lower = (name ?? '').trim().toLowerCase();
  if (lower.includes('2007') || lower.includes('2010')) return 'office2007';
  if (lower.includes('subtle')) return 'subtle';
  if (lower.includes('banded')) return 'bandedEdges';
  if (lower.includes('smokey') || lower.includes('smoky')) return 'smokeyGlass';
  if (lower.includes('glow')) return 'glowEdge';
  if (lower.includes('grunge')) return 'grungeTexture';
  if (lower.includes('frosted')) return 'frostedGlass';
  if (lower.includes('top shadow') || lower.includes('topshadow')) return 'topShadow';
  if (lower.includes('inset')) return 'inset';
  if (lower.includes('milk')) return 'milkGlass';
  if (lower.includes('riblet')) return 'riblet';
  if (lower.includes('reflection')) return 'reflection';
  if (lower.includes('extreme')) return 'extremeShadow';
  if (lower.includes('glossy')) return 'glossy';
  return 'office';
}

/**
 * Parses an OOXML `xl/theme/theme1.xml` part into a structured `WorkbookTheme`.
 */
export function readWorkbookTheme(themeBytes: Uint8Array | undefined): WorkbookTheme | undefined {
  if (!themeBytes) return undefined;
  let root;
  try {
    root = parseXmlPart(themeBytes, 'The XLSX theme part').root;
  } catch {
    return undefined;
  }
  const themeElements = firstChild(root, 'themeElements');
  if (!themeElements) return undefined;

  const fallbackColors = defaultWorkbookTheme.colors;
  const clrScheme = firstChild(themeElements, 'clrScheme');
  const colorRecord: Record<string, string> = {
    name: (attr(clrScheme, 'name')?.trim() || fallbackColors.name).slice(0, 128),
  };
  for (const slot of themeColorSlots) {
    const slotEl = clrScheme ? firstChild(clrScheme, slot) : undefined;
    const srgb = slotEl ? parseRgbHex(attr(firstChild(slotEl, 'srgbClr'), 'val')) : undefined;
    const sys = slotEl ? parseRgbHex(attr(firstChild(slotEl, 'sysClr'), 'lastClr')) : undefined;
    colorRecord[slot] = srgb ?? sys ?? fallbackColors[slot];
  }
  const colors = colorRecord as unknown as WorkbookThemeColors;

  const fontScheme = firstChild(themeElements, 'fontScheme');
  const majorEl = fontScheme ? firstChild(fontScheme, 'majorFont') : undefined;
  const minorEl = fontScheme ? firstChild(fontScheme, 'minorFont') : undefined;
  const majorTypeface = (attr(firstChild(majorEl, 'latin'), 'typeface')?.trim() || defaultWorkbookTheme.fonts.major).slice(0, 128);
  const minorTypeface = (attr(firstChild(minorEl, 'latin'), 'typeface')?.trim() || defaultWorkbookTheme.fonts.minor).slice(0, 128);
  const fonts = {
    name: (attr(fontScheme, 'name')?.trim() || defaultWorkbookTheme.fonts.name).slice(0, 128),
    major: majorTypeface,
    minor: minorTypeface,
  };

  const fmtScheme = firstChild(themeElements, 'fmtScheme');
  const effectsName = attr(fmtScheme, 'name')?.trim();
  const effects = mapFmtSchemeNameToPreset(effectsName);
  const themeName = (attr(root, 'name')?.trim() || defaultWorkbookTheme.name).slice(0, 128);

  return {
    name: themeName,
    colors,
    fonts,
    effects,
    ...(effectsName ? { effectsName: effectsName.slice(0, 128) } : {}),
  };
}

function colorSlotXml(slot: string, hex: string): string {
  const upper = hex.toUpperCase();
  if (slot === 'lt1' && upper === 'FFFFFF') {
    return `<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>`;
  }
  if (slot === 'dk1' && upper === '000000') {
    return `<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>`;
  }
  return `<a:${slot}><a:srgbClr val="${escapeAttribute(upper)}"/></a:${slot}>`;
}

/** ECMA-376 §20.1.6.2 CT_ColorScheme strict XSD sequence order (differs from SpreadsheetML theme index order). */
const clrSchemeXmlOrder = [
  'dk1', 'lt1', 'dk2', 'lt2',
  'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
  'hlink', 'folHlink',
] as const;

/**
 * Serializes a `WorkbookTheme` to a valid ECMA-376 `xl/theme/theme1.xml` part.
 */
export function writeWorkbookThemeXml(theme: WorkbookTheme = defaultWorkbookTheme): string {
  const c = theme.colors;
  const f = theme.fonts;
  const presetLabel = theme.effectsName ?? builtInEffectPresets.find(p => p.id === theme.effects)?.label ?? 'Office';
  const clrSchemeXml = clrSchemeXmlOrder.map(slot => colorSlotXml(slot, c[slot])).join('');

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<a:theme xmlns:a="${drawingMlNamespace}" name="${escapeAttribute(theme.name)}">` +
    '<a:themeElements>' +
    `<a:clrScheme name="${escapeAttribute(c.name)}">${clrSchemeXml}</a:clrScheme>` +
    `<a:fontScheme name="${escapeAttribute(f.name)}">` +
    `<a:majorFont><a:latin typeface="${escapeAttribute(f.major)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
    `<a:minorFont><a:latin typeface="${escapeAttribute(f.minor)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>` +
    '</a:fontScheme>' +
    `<a:fmtScheme name="${escapeAttribute(presetLabel)}">` +
    '<a:fillStyleLst>' +
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
    '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:satMod val="105000"/><a:tint val="67000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="103000"/><a:shade val="75000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>' +
    '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:satMod val="103000"/><a:lumMod val="102000"/><a:tint val="94000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="99000"/><a:satMod val="120000"/><a:shade val="78000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>' +
    '</a:fillStyleLst>' +
    '<a:lnStyleLst>' +
    '<a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>' +
    '<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>' +
    '<a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>' +
    '</a:lnStyleLst>' +
    '<a:effectStyleLst>' +
    '<a:effectStyle><a:effectLst/></a:effectStyle>' +
    '<a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>' +
    '<a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>' +
    '</a:effectStyleLst>' +
    '<a:bgFillStyleLst>' +
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
    '<a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill>' +
    '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="63000"/><a:satMod val="120000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>' +
    '</a:bgFillStyleLst>' +
    '</a:fmtScheme>' +
    '</a:themeElements>' +
    '<a:objectDefaults/><a:extraClrSchemeLst/>' +
    '</a:theme>'
  );
}

void builtInColorPalettes;
void builtInFontPairs;
