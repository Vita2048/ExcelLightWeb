import type { Element } from '@xmldom/xmldom';
import type { DefaultShapeStyle, DrawingBorderStyle, DrawingFillStyle, DrawingLineDash, DrawingTextStyle } from '../../core/drawing';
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

const emuPerPt = 12_700;

const dashToOoxml: Readonly<Record<DrawingLineDash, string>> = {
  solid: 'solid',
  roundDot: 'sysDot',
  squareDot: 'dot',
  dash: 'dash',
  dashDot: 'dashDot',
  longDash: 'lgDash',
  longDashDot: 'lgDashDot',
  longDashDotDot: 'lgDashDotDot',
};

const ooxmlToDash: Readonly<Record<string, DrawingLineDash>> = {
  solid: 'solid',
  dash: 'dash',
  dot: 'squareDot',
  sysdot: 'roundDot',
  sysdash: 'dash',
  dashdot: 'dashDot',
  sysdashdot: 'dashDot',
  lgdash: 'longDash',
  lgdashdot: 'longDashDot',
  lgdashdotdot: 'longDashDotDot',
};

const schemeSlotIndex: Readonly<Record<string, number>> = {
  lt1: 0, dk1: 1, lt2: 2, dk2: 3,
  accent1: 4, accent2: 5, accent3: 6, accent4: 7, accent5: 8, accent6: 9,
  hlink: 10, folhlink: 11, tx1: 1, bg1: 0, tx2: 3, bg2: 2,
};

function resolveThemeColorEl(el: Element | undefined, themeColors?: readonly string[]): string | undefined {
  if (!el) return undefined;
  const srgb = firstChild(el, 'srgbClr');
  if (srgb) return parseRgbHex(attr(srgb, 'val'));
  const scheme = firstChild(el, 'schemeClr');
  if (scheme && themeColors) {
    const val = (attr(scheme, 'val') ?? '').toLowerCase();
    const idx = schemeSlotIndex[val];
    if (idx !== undefined) return parseRgbHex(themeColors[idx]);
  }
  return undefined;
}

/**
 * Parses `<a:objectDefaults><a:spDef>` from `xl/theme/theme1.xml` into a `DefaultShapeStyle`.
 */
export function readDefaultShapeStyle(
  themeBytes: Uint8Array | undefined,
  themeColors?: readonly string[],
): DefaultShapeStyle | undefined {
  if (!themeBytes) return undefined;
  let root;
  try {
    root = parseXmlPart(themeBytes, 'The XLSX theme part').root;
  } catch {
    return undefined;
  }
  const objectDefaults = firstChild(root, 'objectDefaults');
  const spDef = objectDefaults ? firstChild(objectDefaults, 'spDef') : undefined;
  if (!spDef) return undefined;
  const spPr = firstChild(spDef, 'spPr');
  if (!spPr) return undefined;

  let fill: DrawingFillStyle = { kind: 'none' };
  let opacity: number | undefined;
  const solidFill = firstChild(spPr, 'solidFill');
  if (solidFill) {
    const colorRgb = resolveThemeColorEl(solidFill, themeColors);
    if (colorRgb) fill = { kind: 'solid', colorRgb };
    const srgbOrScheme = firstChild(solidFill, 'srgbClr') ?? firstChild(solidFill, 'schemeClr');
    const alphaEl = srgbOrScheme ? firstChild(srgbOrScheme, 'alpha') : undefined;
    const rawAlpha = alphaEl ? attr(alphaEl, 'val')?.trim() : undefined;
    if (rawAlpha) {
      const alphaVal = Number(rawAlpha);
      if (Number.isFinite(alphaVal) && alphaVal >= 0 && alphaVal < 100_000) {
        opacity = Math.round((alphaVal / 100_000) * 1000) / 1000;
      }
    }
  } else if (firstChild(spPr, 'noFill')) {
    fill = { kind: 'none' };
  }

  let outline: DrawingBorderStyle = {};
  const ln = firstChild(spPr, 'ln');
  if (ln) {
    const wRaw = Number(attr(ln, 'w') ?? '');
    const width = Number.isFinite(wRaw) && wRaw > 0 ? Math.round((wRaw / emuPerPt) * 100) / 100 : undefined;
    const lnSolid = firstChild(ln, 'solidFill');
    const colorRgb = lnSolid ? resolveThemeColorEl(lnSolid, themeColors) : undefined;
    const dashRaw = (attr(firstChild(ln, 'prstDash'), 'val') ?? '').toLowerCase();
    const dash = ooxmlToDash[dashRaw];
    outline = {
      ...(colorRgb && { colorRgb }),
      ...(width !== undefined && { width }),
      ...(dash && { dash }),
    };
  }

  let textColorRgb = 'FFFFFF';
  let textStyleDraft: Partial<DrawingTextStyle> | undefined;
  const lstStyle = firstChild(spDef, 'lstStyle');
  const lvl1 = lstStyle ? firstChild(lstStyle, 'lvl1pPr') : undefined;
  const defRPr = lvl1 ? firstChild(lvl1, 'defRPr') : undefined;
  if (defRPr) {
    const txtColor = resolveThemeColorEl(firstChild(defRPr, 'solidFill'), themeColors);
    if (txtColor) textColorRgb = txtColor;
    const szRaw = Number(attr(defRPr, 'sz') ?? '');
    const fontSize = Number.isFinite(szRaw) && szRaw > 0 ? szRaw / 100 : undefined;
    const bold = attr(defRPr, 'b') === '1' || attr(defRPr, 'b') === 'true' ? true : undefined;
    const italic = attr(defRPr, 'i') === '1' || attr(defRPr, 'i') === 'true' ? true : undefined;
    const fontFamily = attr(firstChild(defRPr, 'latin'), 'typeface')?.trim() || undefined;
    if (txtColor || fontSize !== undefined || bold || italic || fontFamily) {
      textStyleDraft = {
        ...(txtColor && { colorRgb: txtColor }),
        ...(fontSize !== undefined && { fontSize }),
        ...(bold && { bold }),
        ...(italic && { italic }),
        ...(fontFamily && { fontFamily }),
      };
    }
  }

  return {
    fill,
    outline,
    textColorRgb,
    ...(textStyleDraft && { textStyle: textStyleDraft }),
    ...(opacity !== undefined && { opacity }),
  };
}

/**
 * Serializes a `WorkbookTheme` to a valid ECMA-376 `xl/theme/theme1.xml` part.
 */
export function writeWorkbookThemeXml(
  theme: WorkbookTheme = defaultWorkbookTheme,
  defaultShapeStyle?: DefaultShapeStyle,
): string {
  const c = theme.colors;
  const f = theme.fonts;
  const presetLabel = theme.effectsName ?? builtInEffectPresets.find(p => p.id === theme.effects)?.label ?? 'Office';
  const clrSchemeXml = clrSchemeXmlOrder.map(slot => colorSlotXml(slot, c[slot])).join('');
  let objectDefaultsXml = '<a:objectDefaults/>';
  if (defaultShapeStyle) {
    const alphaXml = defaultShapeStyle.opacity !== undefined && defaultShapeStyle.opacity < 1
      ? `<a:alpha val="${Math.round(Math.max(0, Math.min(1, defaultShapeStyle.opacity)) * 100_000)}"/>`
      : '';
    const fillXml = defaultShapeStyle.fill.kind === 'none'
      ? '<a:noFill/>'
      : `<a:solidFill><a:srgbClr val="${escapeAttribute((defaultShapeStyle.fill.colorRgb ?? '4472C4').toUpperCase())}">${alphaXml}</a:srgbClr></a:solidFill>`;
    const widthEmu = Math.round((defaultShapeStyle.outline.width ?? 1.25) * emuPerPt);
    const lnFillXml = defaultShapeStyle.outline.colorRgb
      ? `<a:solidFill><a:srgbClr val="${escapeAttribute(defaultShapeStyle.outline.colorRgb.toUpperCase())}"/></a:solidFill>`
      : '<a:noFill/>';
    const dashXml = defaultShapeStyle.outline.dash
      ? `<a:prstDash val="${dashToOoxml[defaultShapeStyle.outline.dash] ?? 'solid'}"/>`
      : '';
    const ts = defaultShapeStyle.textStyle;
    const rPrAttrs = [
      ...(ts?.fontSize !== undefined ? [`sz="${Math.round(ts.fontSize * 100)}"`] : []),
      ...(ts?.bold ? ['b="1"'] : []),
      ...(ts?.italic ? ['i="1"'] : []),
    ];
    const rPrAttrStr = rPrAttrs.length > 0 ? ' ' + rPrAttrs.join(' ') : '';
    const latinXml = ts?.fontFamily ? `<a:latin typeface="${escapeAttribute(ts.fontFamily)}"/>` : '';
    const txtHex = (ts?.colorRgb ?? defaultShapeStyle.textColorRgb).toUpperCase();
    objectDefaultsXml =
      '<a:objectDefaults><a:spDef>' +
      `<a:spPr>${fillXml}<a:ln w="${widthEmu}">${lnFillXml}${dashXml}</a:ln></a:spPr>` +
      '<a:bodyPr/>' +
      `<a:lstStyle><a:lvl1pPr><a:defRPr${rPrAttrStr}><a:solidFill><a:srgbClr val="${escapeAttribute(txtHex)}"/></a:solidFill>${latinXml}</a:defRPr></a:lvl1pPr></a:lstStyle>` +
      '<a:style><a:lnRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></a:style>' +
      '</a:spDef></a:objectDefaults>';
  }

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
    `${objectDefaultsXml}<a:extraClrSchemeLst/>` +
    '</a:theme>'
  );
}

void builtInColorPalettes;
void builtInFontPairs;
