import type { Element } from '@xmldom/xmldom';
import type { CustomCellStyle } from '../../core/cell-styles';
import { normalizeDxfStyle } from '../../core/conditional-format';
import {
  normalizeOoxmlPivotStyle,
  pivotStyleElementKeys,
  type CustomPivotStyle,
  type CustomPivotStyleId,
  type PivotStyleElementKey,
  type PivotStyleId,
} from '../../core/pivot-style';
import {
  normalizeOoxmlTableStyle,
  tableStyleElementKeys,
  type CustomTableStyle,
  type CustomTableStyleId,
  type TableElementFormat,
  type TableStyleElementKey,
  type TableStyleId,
} from '../../core/table-style';
import type { CellTextRun, CellRunStyle } from '../../core/rich-text';
import { isFontFamily } from '../../core/formats/appearance';
import {
  defaultWorkbookTheme,
  themeColorSlotToIndex,
  type ThemeColorRef,
  type ThemeFontScheme,
  type WorkbookTheme,
  type WorkbookThemeFonts,
} from '../../core/theme';
import type { CellBorder, CellFill, CellStyle } from '../../core/workbook';
import { borderStyles } from '../../core/formats/borders';
import { fillPatterns, type FillShading } from '../../core/formats/appearance';
import { attr, childElements, escapeAttribute, firstChild, parseInvariantNumber, parseXmlPart } from './xlsx-xml';
import {
  defaultOfficeThemeColors,
  readCustomIndexedColors,
  resolveOoxmlColor,
  type OoxmlColorResult,
} from './xlsx-colors';
import { exchangeCodes, XlsxReport } from './xlsx-report';

/** ECMA/ISO built-in number formats. Localized IDs without an explicit code are reported on import. */
const builtInFormats: Readonly<Record<number, string>> = Object.freeze({
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00',
  9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'mm-dd-yy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM',
  20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yy h:mm', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss', 46: '[h]:mm:ss',
  47: 'mmss.0', 48: '##0.0E+0', 49: '@',
});
const builtInByCode = new Map(Object.entries(builtInFormats).map(([id, code]) => [code, Number(id)]));
const ooxmlBorderStyles = new Set(Object.keys(borderStyles).filter(name => name !== 'none'));

type ColorRead = OoxmlColorResult;

interface ColorContext {
  readonly themeColors: readonly string[];
  readonly indexedPalette?: readonly string[] | undefined;
}

const defaultColorContext: ColorContext = { themeColors: defaultOfficeThemeColors };

function readColor(
  element: Element | undefined,
  report: XlsxReport,
  code: string,
  detail: string,
  defaultTheme: boolean,
  colors: ColorContext = defaultColorContext,
): ColorRead {
  const result = resolveOoxmlColor(element, colors.themeColors, {
    defaultTheme,
    ...(colors.indexedPalette ? { indexedPalette: colors.indexedPalette } : {}),
  });
  if (result === 'loss') {
    report.add(code, detail);
  }
  return result;
}

function flag(element: Element | undefined): boolean {
  if (!element) return false;
  const value = attr(element, 'val');
  return value !== '0' && value !== 'false';
}

type UnderlineStyle = 'none' | 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';

interface FontRecord {
  readonly bold: boolean;
  readonly italic: boolean;
  readonly strikethrough: boolean;
  readonly underline: UnderlineStyle;
  readonly script?: 'superscript' | 'subscript';
  readonly family?: string;
  readonly fontScheme?: ThemeFontScheme;
  readonly size?: number;
  readonly color?: string;
  readonly colorTheme?: ThemeColorRef;
  readonly shadow: boolean;
}

function parseUnderlineValue(element: Element, report?: XlsxReport): UnderlineStyle {
  const value = attr(element, 'val') ?? 'single';
  if (value === 'single' || value === 'double' || value === 'singleAccounting' || value === 'doubleAccounting' || value === 'none') {
    return value;
  }
  report?.add(exchangeCodes.richText, 'Unsupported rich-text run properties were omitted.');
  return 'single';
}

function parseClampedFontSize(element: Element | undefined, report: XlsxReport, warnInvalid = false): number | undefined {
  const rawSize = attr(element, 'val');
  if (rawSize === undefined) return undefined;
  let size: number | undefined;
  try {
    size = parseInvariantNumber(rawSize, 'Font size is invalid.');
  } catch {
    if (warnInvalid) report.add(exchangeCodes.richText, 'Unsupported rich-text run properties were omitted.');
    return undefined;
  }
  if (size < 6 || size > 72) {
    report.add(exchangeCodes.fontSize, 'Font sizes outside 6-72 points were clamped.');
    return Math.min(72, Math.max(6, size));
  }
  return size;
}

function readFontColorRgb(element: Element, report: XlsxReport, colors: ColorContext): string | undefined {
  const color = readColor(firstChild(element, 'color'), report, exchangeCodes.themeFont,
    'Non-default theme/indexed font colors are omitted; explicit RGB colors are preserved.', true, colors);
  return color === 'default' || color === 'loss' ? undefined : color.rgb;
}

function readFont(
  element: Element,
  report: XlsxReport,
  colors: ColorContext = defaultColorContext,
  defaultFamily = 'Calibri',
  defaultSize = 11,
  themeFonts?: WorkbookThemeFonts,
): FontRecord {
  const underlineEl = firstChild(element, 'u');
  const underline: UnderlineStyle = underlineEl ? parseUnderlineValue(underlineEl) : 'none';
  const vertAlign = attr(firstChild(element, 'vertAlign'), 'val');
  const rawName = attr(firstChild(element, 'name'), 'val');
  const rawScheme = attr(firstChild(element, 'scheme'), 'val');
  const fontScheme: ThemeFontScheme | undefined = rawScheme === 'major' || rawScheme === 'minor' ? rawScheme : undefined;
  const effectiveName = fontScheme && themeFonts
    ? (fontScheme === 'major' ? themeFonts.major : themeFonts.minor) || rawName
    : rawName;
  const size = parseClampedFontSize(firstChild(element, 'sz'), report);
  const colorResult = readColor(firstChild(element, 'color'), report, exchangeCodes.themeFont,
    'Non-default theme/indexed font colors are omitted; explicit RGB colors are preserved.', true, colors);
  const textRgb = colorResult === 'default' || colorResult === 'loss' ? undefined : colorResult.rgb;
  const colorTheme = colorResult !== 'default' && colorResult !== 'loss' ? colorResult.themeRef : undefined;
  return {
    bold: flag(firstChild(element, 'b')),
    italic: flag(firstChild(element, 'i')),
    strikethrough: flag(firstChild(element, 'strike')),
    underline,
    ...(vertAlign === 'superscript' || vertAlign === 'subscript' ? { script: vertAlign } : {}),
    ...(effectiveName && effectiveName !== defaultFamily ? { family: effectiveName } : {}),
    ...(fontScheme ? { fontScheme } : {}),
    ...(size !== undefined && Math.abs(size - defaultSize) >= .001 ? { size } : {}),
    ...(textRgb !== undefined ? { color: textRgb } : {}),
    ...(colorTheme !== undefined ? { colorTheme } : {}),
    shadow: flag(firstChild(element, 'shadow')),
  };
}

interface FillRecord {
  readonly fillRgb?: string;
  readonly fillTheme?: ThemeColorRef;
  readonly fillDetails?: CellFill;
  readonly gradient?: { readonly fillRgb: string; readonly fillDetails: CellFill };
}

function stopRgb(stop: Element, colors: ColorContext = defaultColorContext): string | undefined {
  const result = resolveOoxmlColor(firstChild(stop, 'color'), colors.themeColors, {
    defaultTheme: false,
    ...(colors.indexedPalette ? { indexedPalette: colors.indexedPalette } : {}),
  });
  return result !== 'default' && result !== 'loss' ? result.rgb : undefined;
}

/** Desktop XlsxGradients.ReadGradientCells: only the canonical 2/3-stop shapes are preserved. */
function readGradient(element: Element, report: XlsxReport, colors: ColorContext = defaultColorContext): { fillRgb: string; fillDetails: CellFill } | undefined {
  const stops = childElements(element, 'stop');
  const colorsList = stops.map(stop => stopRgb(stop, colors));
  const positions = stops.map(stop => {
    const value = attr(stop, 'position');
    if (value === undefined) return 0;
    try { return parseInvariantNumber(value, 'Gradient stop position is invalid.'); } catch { return NaN; }
  });
  if ((stops.length !== 2 && stops.length !== 3) || colorsList.some(color => !color) ||
    positions[0] !== 0 || positions.at(-1) !== 1 ||
    (stops.length === 3 && (positions[1] !== .5 || colorsList[2] !== colorsList[0]))) {
    report.add(exchangeCodes.gradientFill, 'Unsupported gradient stops/colors were omitted.');
    return undefined;
  }
  const color = colorsList[0]!;
  const second = colorsList[1]!;
  let shading: FillShading;
  let variant: number;
  if (attr(element, 'type') === 'path') {
    const left = numericAttribute(element, 'left', 0);
    const top = numericAttribute(element, 'top', 0);
    shading = (left === .5 || left === .25) && left === top ? 'center' : 'corner';
    variant = shading === 'center' ? (left === .25 ? 2 : 0) : (left >= .5 ? 1 : 0) + (top >= .5 ? 2 : 0);
  } else {
    const degree = ((numericAttribute(element, 'degree', 0) % 360) + 360) % 360;
    const direction = degree % 180;
    shading = direction === 90 ? 'horizontal' : direction === 0 ? 'vertical' :
      direction === 45 ? 'diagonalDown' : direction === 135 ? 'diagonalUp' : 'vertical';
    if (direction !== 0 && direction !== 45 && direction !== 90 && direction !== 135) {
      report.add(exchangeCodes.gradientFill, 'Nonstandard gradient angle was approximated.');
    }
    variant = (degree >= 180 ? 1 : 0) + (stops.length === 3 ? 2 : 0);
  }
  return { fillRgb: color, fillDetails: { pattern: 'none', gradientRgb: second, shading, variant } };
}

function numericAttribute(element: Element, name: string, fallback: number): number {
  const value = attr(element, name);
  if (value === undefined) return fallback;
  try { return parseInvariantNumber(value, 'XLSX style attribute is invalid.'); } catch { return fallback; }
}

function readFill(element: Element, report: XlsxReport, colors: ColorContext = defaultColorContext): FillRecord {
  const gradient = firstChild(element, 'gradientFill');
  if (gradient) {
    const parsed = readGradient(gradient, report, colors);
    return parsed ? { fillRgb: parsed.fillRgb, fillDetails: parsed.fillDetails, gradient: parsed } : {};
  }
  const pattern = firstChild(element, 'patternFill');
  if (!pattern) return {};
  const patternType = attr(pattern, 'patternType');
  if (!patternType || patternType === 'none') return {};
  const foreground = readColor(firstChild(pattern, 'fgColor'), report, exchangeCodes.themeFill,
    'A non-RGB fill was omitted.', false, colors);
  const background = readColor(firstChild(pattern, 'bgColor'), report, exchangeCodes.themeFill,
    'A non-RGB fill was omitted.', false, colors);
  if (patternType === 'solid') {
    const chosen = foreground !== 'default' && foreground !== 'loss' ? foreground :
      background !== 'default' && background !== 'loss' ? background : undefined;
    return chosen ? { fillRgb: chosen.rgb, ...(chosen.themeRef ? { fillTheme: chosen.themeRef } : {}) } : {};
  }
  if (!Object.hasOwn(fillPatterns, patternType)) {
    report.add(exchangeCodes.patternFill, 'Unsupported fill patterns were omitted.');
    return {};
  }
  const patternRgb = foreground !== 'default' && foreground !== 'loss' ? foreground.rgb : undefined;
  const backgroundRgb = background !== 'default' && background !== 'loss' ? background.rgb : undefined;
  if (!patternRgb && !backgroundRgb) return {};
  return {
    ...(backgroundRgb ? { fillRgb: backgroundRgb } : {}),
    fillDetails: { pattern: patternType, ...(patternRgb ? { patternRgb } : {}) },
  };
}

interface BorderRecord {
  readonly edges: Readonly<Partial<Record<'top' | 'right' | 'bottom' | 'left', CellBorder>>>;
  readonly diagonal?: CellBorder;
  readonly diagonalUp: boolean;
  readonly diagonalDown: boolean;
}

function readBorder(element: Element, report: XlsxReport, colors: ColorContext = defaultColorContext): BorderRecord {
  const edges: Partial<Record<'top' | 'right' | 'bottom' | 'left', CellBorder>> = {};
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const record = firstChild(element, side);
    const pen = record ? readPen(record, report, colors) : undefined;
    if (pen) edges[side] = pen;
  }
  const diagonalRecord = firstChild(element, 'diagonal');
  const diagonal = diagonalRecord ? readPen(diagonalRecord, report, colors) : undefined;
  return {
    edges,
    ...(diagonal ? { diagonal } : {}),
    diagonalUp: attr(element, 'diagonalUp') === '1' || attr(element, 'diagonalUp') === 'true',
    diagonalDown: attr(element, 'diagonalDown') === '1' || attr(element, 'diagonalDown') === 'true',
  };
}

function readPen(element: Element, report: XlsxReport, colors: ColorContext = defaultColorContext): CellBorder | undefined {
  const style = attr(element, 'style');
  if (style === undefined || style === 'none') return undefined;
  if (!ooxmlBorderStyles.has(style)) {
    report.add(exchangeCodes.borderStyles, 'Unsupported border line styles were omitted.');
    return undefined;
  }
  const color = readColor(firstChild(element, 'color'), report, exchangeCodes.borderColors,
    'Theme/indexed border colors are replaced by Automatic; explicit RGB colors are retained.', true, colors);
  return {
    style,
    ...(color !== 'default' && color !== 'loss' ? { rgb: color.rgb } : {}),
    ...(color !== 'default' && color !== 'loss' && color.themeRef ? { colorTheme: color.themeRef } : {}),
  };
}

interface XfRecord {
  readonly fontId: number;
  readonly fillId: number;
  readonly borderId: number;
  readonly numFmtId: number;
  readonly alignment?: Element;
  readonly protection?: Element;
  readonly quotePrefix?: boolean;
}

export function readDxfElement(element: Element, report: XlsxReport,
  numberFormatForId: (id: number | undefined) => string | undefined = () => undefined,
  colors: ColorContext = defaultColorContext): CellStyle | undefined {
  const fontEl = firstChild(element, 'font');
  const font = fontEl ? readFont(fontEl, report, colors) : undefined;
  if (font?.shadow) report.add(exchangeCodes.fontEffects, 'Unsupported font effects are omitted.');
  const fillEl = firstChild(element, 'fill');
  let fill: FillRecord | undefined;
  if (fillEl) {
    const gradient = firstChild(fillEl, 'gradientFill');
    const pattern = firstChild(fillEl, 'patternFill');
    if (gradient || (pattern && attr(pattern, 'patternType') && attr(pattern, 'patternType') !== 'solid')) {
      fill = readFill(fillEl, report, colors);
    } else if (pattern) {
      const patternType = attr(pattern, 'patternType');
      if (patternType !== 'none') {
        const bg = readColor(firstChild(pattern, 'bgColor'), report, exchangeCodes.themeFill, 'A non-RGB fill was omitted.', false, colors);
        const fg = readColor(firstChild(pattern, 'fgColor'), report, exchangeCodes.themeFill, 'A non-RGB fill was omitted.', false, colors);
        const solid = bg !== 'default' && bg !== 'loss' ? bg.rgb :
          fg !== 'default' && fg !== 'loss' ? fg.rgb : undefined;
        if (solid) fill = { fillRgb: solid };
      }
    }
  }
  const borderEl = firstChild(element, 'border');
  const border = borderEl ? readBorder(borderEl, report, colors) : undefined;
  const legacyBorders = border ? legacyBorderText(border, font?.color) : undefined;
  const numFmtEl = firstChild(element, 'numFmt');
  const rawFormatCode = attr(numFmtEl, 'formatCode');
  const rawNumFmtId = attr(numFmtEl, 'numFmtId');
  const numberFormat = rawFormatCode && rawFormatCode !== 'General'
    ? rawFormatCode
    : rawNumFmtId !== undefined
      ? numberFormatForId(Number(rawNumFmtId))
      : undefined;

  const raw: CellStyle = {
    ...(font?.bold ? { bold: true } : {}),
    ...(numberFormat ? { numberFormat } : {}),
    ...(fill?.fillRgb ? { fillRgb: fill.fillRgb } : {}),
    ...(font?.family ? { fontFamily: font.family } : {}),
    ...(font?.size !== undefined ? { fontSize: font.size } : {}),
    ...(font?.italic ? { italic: true } : {}),
    ...(font && font.underline !== 'none' ? { underline: true } : {}),
    ...(font?.color ? { textRgb: font.color } : {}),
    ...(legacyBorders ? { borders: legacyBorders } : {}),
    ...(font?.underline === 'double' || font?.underline === 'doubleAccounting' ? { doubleUnderline: true } : {}),
    ...(font?.strikethrough ? { strikethrough: true } : {}),
    ...(font?.script ? { script: font.script } : {}),
    ...(font?.underline === 'singleAccounting' || font?.underline === 'doubleAccounting'
      ? { underlineKind: font.underline } : {}),
    ...(fill?.fillDetails ? { fillDetails: fill.fillDetails } : {}),
    ...(!legacyBorders && border && Object.keys(borderDetails(border)).length > 0
      ? { borderDetails: borderDetails(border) } : {}),
  };
  const normalized = normalizeDxfStyle(raw);
  return Object.keys(normalized).length > 0 ? normalized : undefined;
}

export interface ReadStyles {
  cellStyle(index: number | undefined): CellStyle | undefined;
  dxfStyle(index: number | undefined): CellStyle | undefined;
  isDateFormatted(index: number | undefined): boolean;
  numberFormatForId(numFmtId: number | undefined): string | undefined;
  /** Custom `<indexedColors>` palette when the styles part defines one. */
  readonly indexedPalette?: readonly string[];
  /** Custom `<tableStyles>` definitions imported from `xl/styles.xml`. */
  readonly customTableStyles?: readonly CustomTableStyle[];
  /** Custom `<tableStyle pivot="1">` definitions imported from `xl/styles.xml`. */
  readonly customPivotStyles?: readonly CustomPivotStyle[];
  /** Default table style name/id from `<tableStyles defaultTableStyle="..."/>`. */
  readonly defaultTableStyle?: TableStyleId;
  /** Default pivot style name/id from `<tableStyles defaultPivotStyle="..."/>`. */
  readonly defaultPivotStyle?: PivotStyleId;
  /** Custom `<cellStyles>` definitions (without `builtinId`) imported from `xl/styles.xml`. */
  readonly customCellStyles?: readonly CustomCellStyle[];
  /** Workbook default font family read from `fontId="0"` (defaults to `Calibri`). */
  readonly defaultFontFamily?: string;
  /** Workbook default font size read from `fontId="0"` when different from `11`. */
  readonly defaultFontSize?: number;
}

const emptyStyles: ReadStyles = Object.freeze({
  cellStyle: () => undefined,
  dxfStyle: () => undefined,
  isDateFormatted: () => false,
  numberFormatForId: () => undefined,
  defaultFontFamily: 'Calibri',
  defaultFontSize: 11,
});

export function readStyles(
  bytes: Uint8Array | undefined,
  report: XlsxReport,
  themeColors: readonly string[] = defaultOfficeThemeColors,
  themeFonts?: WorkbookThemeFonts,
): ReadStyles {
  if (!bytes) return emptyStyles;
  const { root } = parseXmlPart(bytes, 'The XLSX styles part');
  const colorContext: ColorContext = {
    themeColors,
    indexedPalette: readCustomIndexedColors(root),
  };
  const numFmts = new Map<number, string>();
  for (const record of childElements(firstChild(root, 'numFmts'), 'numFmt')) {
    const id = Number(attr(record, 'numFmtId'));
    const code = attr(record, 'formatCode');
    if (Number.isInteger(id) && code !== undefined) numFmts.set(id, code);
  }
  const fontElements = childElements(firstChild(root, 'fonts'), 'font');
  const rawDefaultFamily = fontElements[0] ? attr(firstChild(fontElements[0], 'name'), 'val')?.trim() : undefined;
  const defaultFontFamily = rawDefaultFamily && rawDefaultFamily.length <= 100 && !/\p{Cc}/u.test(rawDefaultFamily)
    ? rawDefaultFamily
    : 'Calibri';
  const parsedDefaultSize = fontElements[0] ? parseClampedFontSize(firstChild(fontElements[0], 'sz'), report) : undefined;
  const defaultFontSize = parsedDefaultSize ?? 11;
  const fonts = fontElements.map(font => readFont(font, report, colorContext, defaultFontFamily, defaultFontSize, themeFonts));
  const fills = childElements(firstChild(root, 'fills'), 'fill').map(fill => readFill(fill, report, colorContext));
  const borders = childElements(firstChild(root, 'borders'), 'border').map(border => readBorder(border, report, colorContext));
  const xfs: XfRecord[] = childElements(firstChild(root, 'cellXfs'), 'xf').map(xf => {
    const applyProtection = attr(xf, 'applyProtection');
    const protection = applyProtection === '0' || applyProtection === 'false'
      ? undefined
      : firstChild(xf, 'protection');
    const quotePrefix = attr(xf, 'quotePrefix') === '1' || attr(xf, 'quotePrefix') === 'true';
    return {
      fontId: numericAttribute(xf, 'fontId', 0),
      fillId: numericAttribute(xf, 'fillId', 0),
      borderId: numericAttribute(xf, 'borderId', 0),
      numFmtId: numericAttribute(xf, 'numFmtId', 0),
      ...(firstChild(xf, 'alignment') ? { alignment: firstChild(xf, 'alignment')! } : {}),
      ...(protection ? { protection } : {}),
      ...(quotePrefix ? { quotePrefix: true } : {}),
    };
  });

  const cached = new Map<number, CellStyle | undefined>();
  const numberFormatForId = (numFmtId: number | undefined, warn = false): string | undefined => {
    if (numFmtId === undefined || numFmtId === 0) return undefined;
    const explicit = numFmts.get(numFmtId);
    if (explicit !== undefined) return explicit === 'General' ? undefined : explicit;
    const builtIn = builtInFormats[numFmtId];
    if (builtIn === undefined) {
      if (warn) {
        report.add(exchangeCodes.numberFormat, 'An unsupported localized built-in number format was omitted; raw numeric values are retained.');
      }
      return undefined;
    }
    return builtIn === 'General' ? undefined : builtIn;
  };
  const formatFor = (index: number | undefined): string | undefined => {
    const xf = index === undefined ? undefined : xfs[index];
    return xf ? numberFormatForId(xf.numFmtId, true) : undefined;
  };

  function buildStyleFromXf(xf: XfRecord, warnNumFmt: boolean): CellStyle | undefined {
    const font = fonts[xf.fontId] ?? fonts[0];
    const fill = fills[xf.fillId];
    const border = borders[xf.borderId];
    const alignment = xf.alignment;
    const numberFormat = numberFormatForId(xf.numFmtId, warnNumFmt);
    const horizontal = attr(alignment, 'horizontal');
    const vertical = attr(alignment, 'vertical');
    const readingOrder = attr(alignment, 'readingOrder');
    const protection = xf.protection;
    const lockedAttr = attr(protection, 'locked');
    const hiddenAttr = attr(protection, 'hidden');
    const textRotationRaw = alignment ? numericAttribute(alignment, 'textRotation', 0) : 0;
    const textRotation = textRotationRaw === 255 ? 255 : textRotationRaw > 90 ? 90 - textRotationRaw : textRotationRaw;
    const indent = alignment ? numericAttribute(alignment, 'indent', 0) : 0;
    const legacyBorders = border ? legacyBorderText(border, font?.color) : undefined;
    const isDefaultBlackFont = xf.fontId === 0 && font?.color === '000000' && font?.colorTheme === undefined;
    const textRgb = isDefaultBlackFont ? undefined : font?.color;
    const style: CellStyle = {
      ...(font?.bold ? { bold: true } : {}),
      ...(numberFormat ? { numberFormat } : {}),
      ...(fill?.fillRgb ? { fillRgb: fill.fillRgb } : {}),
      ...(fill?.fillTheme ? { fillTheme: fill.fillTheme } : {}),
      ...(font?.family ? { fontFamily: font.family } : {}),
      ...(font?.fontScheme && (xf.fontId !== 0 || font.fontScheme === 'major') ? { fontScheme: font.fontScheme } : {}),
      ...(font?.size !== undefined ? { fontSize: font.size } : {}),
      ...(font?.italic ? { italic: true } : {}),
      ...(font && font.underline !== 'none' ? { underline: true } : {}),
      ...(textRgb ? { textRgb } : {}),
      ...(font?.colorTheme ? { textTheme: font.colorTheme } : {}),
      ...(legacyBorders ? { borders: legacyBorders } : {}),
      ...(horizontal && ['left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'].includes(horizontal)
        ? { alignment: horizontal } : {}),
      ...(attr(alignment, 'wrapText') === '1' || attr(alignment, 'wrapText') === 'true' ? { wrap: true } : {}),
      ...(font?.underline === 'double' || font?.underline === 'doubleAccounting' ? { doubleUnderline: true } : {}),
      ...(vertical && ['top', 'center', 'justify', 'distributed'].includes(vertical)
        ? { verticalAlignment: vertical } : {}),
      ...(font?.strikethrough ? { strikethrough: true } : {}),
      ...(font?.script ? { script: font.script } : {}),
      ...(font?.underline === 'singleAccounting' || font?.underline === 'doubleAccounting'
        ? { underlineKind: font.underline } : {}),
      ...(fill?.fillDetails ? { fillDetails: fill.fillDetails } : {}),
      ...(!legacyBorders && border && Object.keys(borderDetails(border)).length > 0
        ? { borderDetails: borderDetails(border) } : {}),
      ...(textRotation !== 0 ? { textRotation } : {}),
      ...(indent !== 0 ? { indent } : {}),
      ...(attr(alignment, 'shrinkToFit') === '1' || attr(alignment, 'shrinkToFit') === 'true' ? { shrinkToFit: true } : {}),
      ...(readingOrder === '1' ? { readingOrder: 'ltr' } : readingOrder === '2' ? { readingOrder: 'rtl' } : {}),
      ...(attr(alignment, 'justifyLastLine') === '1' || attr(alignment, 'justifyLastLine') === 'true'
        ? { justifyLastLine: true } : {}),
      ...(lockedAttr === '0' || lockedAttr === 'false' ? { locked: false } : {}),
      ...(hiddenAttr === '1' || hiddenAttr === 'true' ? { hidden: true } : {}),
      ...(xf.quotePrefix ? { quotePrefix: true } : {}),
    };
    const result = Object.keys(style).length > 0 ? style : undefined;
    if (font?.shadow) report.add(exchangeCodes.fontEffects, 'Unsupported font effects are omitted.');
    return result;
  }

  function cellStyle(index: number | undefined): CellStyle | undefined {
    if (index === undefined) return undefined;
    if (cached.has(index)) return cached.get(index);
    const xf = xfs[index];
    if (!xf) return undefined;
    const result = buildStyleFromXf(xf, true);
    cached.set(index, result);
    return result;
  }

  function isDateFormatted(index: number | undefined): boolean {
    const xf = index === undefined ? undefined : xfs[index];
    if (!xf) return false;
    if (xf.numFmtId >= 14 && xf.numFmtId <= 17) return true;
    const format = formatFor(index) ?? '';
    const stripped = format.replace(/"[^"]*"|\\./gu, '').toLowerCase();
    return stripped.includes('y') || stripped.includes('d');
  }

  const dxfRecords = childElements(firstChild(root, 'dxfs'), 'dxf');
  const dxfCached = new Map<number, CellStyle | undefined>();
  function dxfStyle(index: number | undefined): CellStyle | undefined {
    if (index === undefined || index < 0 || index >= dxfRecords.length) return undefined;
    if (dxfCached.has(index)) return dxfCached.get(index);
    const parsed = readDxfElement(dxfRecords[index]!, report, id => numberFormatForId(id, false), colorContext);
    dxfCached.set(index, parsed);
    return parsed;
  }

  const tableStylesEl = firstChild(root, 'tableStyles');
  const customTableStyles: CustomTableStyle[] = [];
  const customPivotStyles: CustomPivotStyle[] = [];
  if (tableStylesEl) {
    for (const tsEl of childElements(tableStylesEl, 'tableStyle')) {
      const isTable = attr(tsEl, 'table') !== '0';
      const isPivot = attr(tsEl, 'pivot') === '1';
      if (!isTable && !isPivot) continue;
      const rawName = (attr(tsEl, 'name') ?? '').trim();
      if (!rawName) continue;
      const tableElements: Partial<Record<TableStyleElementKey, TableElementFormat>> = {};
      const pivotElements: Partial<Record<PivotStyleElementKey, TableElementFormat>> = {};
      for (const elNode of childElements(tsEl, 'tableStyleElement')) {
        const elType = attr(elNode, 'type');
        if (!elType) continue;
        const dxfIdAttr = attr(elNode, 'dxfId');
        const dxf = dxfIdAttr !== undefined ? dxfStyle(Number(dxfIdAttr)) : undefined;
        const sizeAttr = attr(elNode, 'size');
        const sizeNum = sizeAttr !== undefined ? Number(sizeAttr) : undefined;
        const stripeSize = sizeNum !== undefined && Number.isInteger(sizeNum) && sizeNum >= 1 && sizeNum <= 9
          ? sizeNum
          : undefined;
        let borderOuter: boolean | undefined;
        let borderRgb: string | undefined;
        if (dxf?.borderDetails) {
          const bd = dxf.borderDetails;
          if (bd.top || bd.bottom || bd.left || bd.right) borderOuter = true;
          borderRgb = bd.top?.rgb ?? bd.bottom?.rgb ?? bd.left?.rgb ?? bd.right?.rgb;
        } else if (dxf?.borders) {
          borderOuter = true;
        }
        const fmt: TableElementFormat = {
          ...(dxf?.fillRgb ? { fillRgb: dxf.fillRgb } : {}),
          ...(dxf?.fillDetails ? { fillDetails: dxf.fillDetails } : {}),
          ...(dxf?.textRgb ? { textRgb: dxf.textRgb } : {}),
          ...(dxf?.bold !== undefined ? { bold: dxf.bold } : {}),
          ...(dxf?.italic !== undefined ? { italic: dxf.italic } : {}),
          ...(dxf?.underline !== undefined ? { underline: dxf.underline } : {}),
          ...(dxf?.strikethrough !== undefined ? { strikethrough: dxf.strikethrough } : {}),
          ...(borderOuter ? { borderOuter: true } : {}),
          ...(borderRgb ? { borderRgb } : {}),
          ...(stripeSize !== undefined ? { stripeSize } : {}),
        };
        if (Object.keys(fmt).length === 0) continue;
        if (isTable && (tableStyleElementKeys as readonly string[]).includes(elType)) {
          tableElements[elType as TableStyleElementKey] = fmt;
        }
        if (isPivot) {
          // ECMA-376 ST_TableStyleType uses "lastColumn" for PivotTable Grand Total Column;
          // still accept "grandTotalColumn" for backwards compatibility with older exports.
          const pivotKey = elType === 'lastColumn' ? 'grandTotalColumn' : elType;
          if ((pivotStyleElementKeys as readonly string[]).includes(pivotKey)) {
            pivotElements[pivotKey as PivotStyleElementKey] = fmt;
          }
        }
      }
      if (isTable) {
        const id = `CustomTableStyle_xlsx_${customTableStyles.length + 1}` as CustomTableStyleId;
        customTableStyles.push({ id, name: rawName.slice(0, 128), elements: tableElements });
      }
      if (isPivot) {
        const id = `CustomPivotStyle_xlsx_${customPivotStyles.length + 1}` as CustomPivotStyleId;
        customPivotStyles.push({ id, name: rawName.slice(0, 128), elements: pivotElements });
      }
    }
  }
  const rawDefaultTableStyle = attr(tableStylesEl, 'defaultTableStyle')?.trim();
  const defaultTableStyle: TableStyleId | undefined = rawDefaultTableStyle
    ? customTableStyles.find(s => s.name.toLowerCase() === rawDefaultTableStyle.toLowerCase())?.id ??
      normalizeOoxmlTableStyle(rawDefaultTableStyle)
    : undefined;
  const rawDefaultPivotStyle = attr(tableStylesEl, 'defaultPivotStyle')?.trim();
  const defaultPivotStyle: PivotStyleId | undefined = rawDefaultPivotStyle
    ? customPivotStyles.find(s => s.name.toLowerCase() === rawDefaultPivotStyle.toLowerCase())?.id ??
      normalizeOoxmlPivotStyle(rawDefaultPivotStyle)
    : undefined;

  const cellStyleXfEls = childElements(firstChild(root, 'cellStyleXfs'), 'xf');
  const cellStylesEl = firstChild(root, 'cellStyles');
  const customCellStyles: CustomCellStyle[] = [];
  if (cellStylesEl && cellStyleXfEls.length > 0) {
    const applyEnabled = (value: string | undefined): boolean => value !== '0' && value !== 'false';
    for (const csEl of childElements(cellStylesEl, 'cellStyle')) {
      if (attr(csEl, 'builtinId') !== undefined) continue;
      const rawName = (attr(csEl, 'name') ?? '').trim();
      if (!rawName) continue;
      const xfId = numericAttribute(csEl, 'xfId', -1);
      if (!Number.isInteger(xfId) || xfId < 0 || xfId >= cellStyleXfEls.length) continue;
      const styleXfEl = cellStyleXfEls[xfId]!;
      const applyProtection = attr(styleXfEl, 'applyProtection');
      const protectionEl = applyProtection === '0' || applyProtection === 'false'
        ? undefined
        : firstChild(styleXfEl, 'protection');
      const styleXfRecord: XfRecord = {
        fontId: numericAttribute(styleXfEl, 'fontId', 0),
        fillId: numericAttribute(styleXfEl, 'fillId', 0),
        borderId: numericAttribute(styleXfEl, 'borderId', 0),
        numFmtId: numericAttribute(styleXfEl, 'numFmtId', 0),
        ...(firstChild(styleXfEl, 'alignment') ? { alignment: firstChild(styleXfEl, 'alignment')! } : {}),
        ...(protectionEl ? { protection: protectionEl } : {}),
      };
      const resolvedStyle = buildStyleFromXf(styleXfRecord, false) ?? {};
      const includeNumber = applyEnabled(attr(styleXfEl, 'applyNumberFormat'));
      const includeFont = applyEnabled(attr(styleXfEl, 'applyFont'));
      const includeFill = applyEnabled(attr(styleXfEl, 'applyFill'));
      const includeBorder = applyEnabled(attr(styleXfEl, 'applyBorder'));
      const includeAlignment = applyEnabled(attr(styleXfEl, 'applyAlignment'));
      const includeProtection = applyEnabled(applyProtection);
      customCellStyles.push({
        id: `CustomCellStyle_xlsx_${customCellStyles.length + 1}`,
        name: rawName.slice(0, 128),
        style: resolvedStyle,
        includeNumber,
        includeFont,
        includeFill,
        includeBorder,
        includeAlignment,
        includeProtection,
      });
    }
  }

  return {
    cellStyle,
    dxfStyle,
    isDateFormatted,
    numberFormatForId: (id: number | undefined) => numberFormatForId(id, false),
    ...(colorContext.indexedPalette ? { indexedPalette: colorContext.indexedPalette } : {}),
    ...(customTableStyles.length > 0 ? { customTableStyles } : {}),
    ...(customPivotStyles.length > 0 ? { customPivotStyles } : {}),
    ...(defaultTableStyle !== undefined ? { defaultTableStyle } : {}),
    ...(defaultPivotStyle !== undefined ? { defaultPivotStyle } : {}),
    ...(customCellStyles.length > 0 ? { customCellStyles } : {}),
    defaultFontFamily,
    defaultFontSize,
  };
}

export interface OoxmlRichText {
  readonly text: string;
  readonly runs?: readonly CellTextRun[];
}

const silentRunProperties = new Set(['family', 'charset', 'scheme']);
const mappedRunProperties = new Set(['rFont', 'name', 'sz', 'b', 'i', 'u', 'strike', 'vertAlign', 'color']);

function preservedText(element: Element): string {
  const raw = element.textContent ?? '';
  const space = element.getAttribute('xml:space')
    ?? element.getAttributeNS('http://www.w3.org/XML/1998/namespace', 'space');
  if (space === 'preserve') return raw;
  return raw.replace(/^[\t\n\r ]+|[\t\n\r ]+$/g, '');
}

function readRunProperties(element: Element, report: XlsxReport, colors: ColorContext): CellRunStyle | undefined {
  for (const child of childElements(element)) {
    const name = child.localName ?? '';
    if (silentRunProperties.has(name) || mappedRunProperties.has(name)) continue;
    report.add(exchangeCodes.richText, 'Unsupported rich-text run properties were omitted.');
  }
  const style: {
    fontFamily?: string;
    fontSize?: number;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    doubleUnderline?: boolean;
    underlineKind?: string;
    strikethrough?: boolean;
    textRgb?: string;
    script?: 'superscript' | 'subscript';
  } = {};
  const bold = firstChild(element, 'b');
  if (bold) style.bold = flag(bold);
  const italic = firstChild(element, 'i');
  if (italic) style.italic = flag(italic);
  const strike = firstChild(element, 'strike');
  if (strike) style.strikethrough = flag(strike);
  const underlineEl = firstChild(element, 'u');
  if (underlineEl) {
    const value = parseUnderlineValue(underlineEl, report);
    if (value === 'none') style.underline = false;
    else {
      style.underline = true;
      if (value === 'double' || value === 'doubleAccounting') style.doubleUnderline = true;
      if (value === 'singleAccounting' || value === 'doubleAccounting') style.underlineKind = value;
    }
  }
  const vertAlign = attr(firstChild(element, 'vertAlign'), 'val');
  if (vertAlign === 'superscript' || vertAlign === 'subscript') style.script = vertAlign;
  else if (vertAlign !== undefined && vertAlign !== 'baseline') {
    report.add(exchangeCodes.richText, 'Unsupported rich-text run properties were omitted.');
  }
  const rawName = attr(firstChild(element, 'rFont'), 'val') ?? attr(firstChild(element, 'name'), 'val');
  if (rawName) {
    if (isFontFamily(rawName)) style.fontFamily = rawName;
    else report.add(exchangeCodes.richText, 'Unsupported rich-text run properties were omitted.');
  }
  const size = parseClampedFontSize(firstChild(element, 'sz'), report, true);
  if (size !== undefined) style.fontSize = size;
  const textRgb = readFontColorRgb(element, report, colors);
  if (textRgb !== undefined) style.textRgb = textRgb;
  return Object.keys(style).length > 0 ? style : undefined;
}

/** Reads a shared-string `<si>` or inline `<is>` item, keeping supported run styles. */
export function readOoxmlRichText(
  element: Element | undefined,
  report: XlsxReport,
  themeColors: readonly string[] = defaultOfficeThemeColors,
  indexedPalette: readonly string[] | undefined = undefined,
): OoxmlRichText {
  if (!element) return { text: '' };
  const colors: ColorContext = {
    themeColors,
    ...(indexedPalette ? { indexedPalette } : {}),
  };
  if (childElements(element, 'rPh').length > 0 || firstChild(element, 'phoneticPr')) {
    report.add(exchangeCodes.richText, 'Phonetic rich-text (rPh) was omitted.');
  }
  const runElements = childElements(element, 'r');
  if (runElements.length === 0) {
    return { text: childElements(element, 't').map(preservedText).join('') };
  }
  const runs: CellTextRun[] = [];
  for (const run of runElements) {
    for (const child of childElements(run)) {
      const name = child.localName ?? '';
      if (name !== 'rPr' && name !== 't') {
        report.add(exchangeCodes.richText, 'Unsupported rich-text run features were omitted.');
      }
    }
    const text = childElements(run, 't').map(preservedText).join('');
    if (text.length === 0) continue;
    const properties = firstChild(run, 'rPr');
    const style = properties ? readRunProperties(properties, report, colors) : undefined;
    runs.push(style ? { text, style } : { text });
  }
  const text = runs.map(run => run.text).join('');
  return runs.some(run => run.style) ? { text, runs } : { text };
}

function borderDetails(border: BorderRecord): NonNullable<CellStyle['borderDetails']> {
  const details: Partial<Record<'top' | 'right' | 'bottom' | 'left' | 'diagonalUp' | 'diagonalDown', CellBorder>> = {
    ...border.edges,
  };
  if (border.diagonal && border.diagonalUp) details.diagonalUp = border.diagonal;
  if (border.diagonal && border.diagonalDown) details.diagonalDown = border.diagonal;
  return details;
}

/** Desktop legacy `borders` letters: four thin edges inked like the font color, with no diagonals. */
function legacyBorderText(border: BorderRecord, fontColor: string | undefined): string | undefined {
  if (border.diagonalUp || border.diagonalDown) return undefined;
  const keys: ('top' | 'right' | 'bottom' | 'left')[] = ['top', 'right', 'bottom', 'left'];
  const text = keys.map((side, index) => {
    const edge = border.edges[side];
    if (!edge) return '';
    if (edge.style !== 'thin' || (edge.rgb ?? '000000') !== (fontColor ?? '000000')) return undefined;
    return 'trbl'[index]!;
  });
  if (text.some(value => value === undefined)) return undefined;
  return text.join('') || undefined;
}

/* ---------------------------------------------------------------- export */

const sideNames = ['left', 'right', 'top', 'bottom'] as const;

export interface StyleWriter {
  /** Register a cell style and return its cellXfs index. Deduplicates fonts, fills, borders and formats. */
  indexOf(style: CellStyle | undefined): number;
  /** Register a differential conditional-format style and return its dxfs index. */
  dxfIndexOf(style: CellStyle): number;
  /** Register a number format code (or return built-in / 0 for General). */
  numberFormatIdOf(format: string | undefined): number;
  /** Register custom table/pivot styles and defaults for `<tableStyles>` emission. */
  registerTableStyles(
    customTableStyles?: readonly CustomTableStyle[],
    defaultTableStyle?: TableStyleId,
    customPivotStyles?: readonly CustomPivotStyle[],
    defaultPivotStyle?: PivotStyleId,
  ): void;
  /** Register custom cell styles for `<cellStyleXfs>` and `<cellStyles>` emission. */
  registerCellStyles(customCellStyles?: readonly CustomCellStyle[]): void;
  /** Serialize the styles part after all cell styles were registered. */
  toXml(): string;
}

export function createStyleWriter(
  theme: WorkbookTheme = defaultWorkbookTheme,
  defaultFontFamily?: string,
  defaultFontSize?: number,
): StyleWriter {
  const defaultMinorFont = defaultFontFamily || theme.fonts.minor || 'Calibri';
  const defaultSize = defaultFontSize ?? 11;
  const numFmts: string[] = [];
  const numFmtIndex = new Map<string, number>();
  const fonts: string[] = [
    `<font><sz val="${defaultSize}"/><color theme="1"/><name val="${escapeAttribute(defaultMinorFont)}"/><family val="2"/><scheme val="minor"/></font>`,
  ];
  const fontIndex = new Map<string, number>([[`|||||${defaultMinorFont}|minor|${defaultSize}||`, 0]]);
  const fills: string[] = [
    '<fill><patternFill patternType="none"/></fill>',
    '<fill><patternFill patternType="gray125"/></fill>',
  ];
  const fillIndex = new Map<string, number>();
  const borders: string[] = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const borderIndex = new Map<string, number>();
  const xfs: string[] = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const xfIndex = new Map<string, number>([['', 0]]);
  const dxfs: string[] = [];
  const dxfIndex = new Map<string, number>();
  const cellStyleXfs: string[] = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'];
  const cellStyles: string[] = ['<cellStyle name="Normal" xfId="0" builtinId="0"/>'];
  let tableStylesXml = '';

  const numberFormatId = (code: string): number => {
    const builtIn = builtInByCode.get(code);
    if (builtIn !== undefined) return builtIn;
    const existing = numFmtIndex.get(code);
    if (existing !== undefined) return existing;
    const id = 164 + numFmts.length;
    numFmts.push(`<numFmt numFmtId="${id}" formatCode="${escapeAttribute(code)}"/>`);
    numFmtIndex.set(code, id);
    return id;
  };

  const fontId = (style: CellStyle): number => {
    const underline = style.underlineKind === 'singleAccounting' ? '<u val="singleAccounting"/>' :
      style.underlineKind === 'doubleAccounting' ? '<u val="doubleAccounting"/>' :
      style.underline ? style.doubleUnderline ? '<u val="double"/>' : '<u/>' : '';
    const fontName = style.fontFamily ?? defaultMinorFont;
    const scheme = style.fontScheme ?? '';
    const colorKey = style.textTheme
      ? `t:${style.textTheme.slot}:${style.textTheme.tint ?? 0}`
      : (style.textRgb ?? '');
    const key = [
      style.bold ? 'b' : '', style.italic ? 'i' : '', style.strikethrough ? 's' : '',
      underline, style.script ?? '', fontName, scheme, String(style.fontSize ?? defaultSize),
      colorKey,
    ].join('|');
    const existing = fontIndex.get(key);
    if (existing !== undefined) return existing;
    const id = fonts.length;
    const colorXml = style.textTheme
      ? `<color theme="${themeColorSlotToIndex(style.textTheme.slot)}"${style.textTheme.tint ? ` tint="${style.textTheme.tint}"` : ''}/>`
      : style.textRgb ? `<color rgb="FF${style.textRgb}"/>` : '<color theme="1"/>';
    const schemeXml = scheme ? `<scheme val="${scheme}"/>` : '';
    fonts.push('<font>' + (style.bold ? '<b/>' : '') + (style.italic ? '<i/>' : '') +
      (style.strikethrough ? '<strike/>' : '') + underline +
      (style.script === 'superscript' ? '<vertAlign val="superscript"/>' :
        style.script === 'subscript' ? '<vertAlign val="subscript"/>' : '') +
      `<sz val="${style.fontSize ?? defaultSize}"/>` +
      colorXml +
      `<name val="${escapeAttribute(fontName)}"/>` + schemeXml + '</font>');
    fontIndex.set(key, id);
    return id;
  };

  const fillId = (style: CellStyle): number => {
    const details = style.fillDetails;
    if (details?.shading) {
      const key = 'gradient|' + [style.fillRgb ?? '', details.gradientRgb ?? '', details.shading,
        details.variant ?? 0].join('|');
      const existing = fillIndex.get(key);
      if (existing !== undefined) return existing;
      const id = fills.length;
      fills.push(gradientFill(style.fillRgb ?? 'FFFFFF', details.gradientRgb ?? 'FFFFFF',
        details.shading as FillShading, details.variant ?? 0));
      fillIndex.set(key, id);
      return id;
    }
    if (details && details.pattern !== 'none') {
      const key = 'pattern|' + [details.pattern, details.patternRgb ?? '', style.fillRgb ?? ''].join('|');
      const existing = fillIndex.get(key);
      if (existing !== undefined) return existing;
      const id = fills.length;
      fills.push(`<fill><patternFill patternType="${details.pattern}">` +
        `<fgColor rgb="FF${details.patternRgb ?? '000000'}"/>` +
        `<bgColor rgb="FF${style.fillRgb ?? 'FFFFFF'}"/></patternFill></fill>`);
      fillIndex.set(key, id);
      return id;
    }
    if (!style.fillRgb && !style.fillTheme) return 0;
    const key = style.fillTheme
      ? `solid|t:${style.fillTheme.slot}:${style.fillTheme.tint ?? 0}`
      : 'solid|' + style.fillRgb;
    const existing = fillIndex.get(key);
    if (existing !== undefined) return existing;
    const id = fills.length;
    const fgXml = style.fillTheme
      ? `<fgColor theme="${themeColorSlotToIndex(style.fillTheme.slot)}"${style.fillTheme.tint ? ` tint="${style.fillTheme.tint}"` : ''}/>`
      : `<fgColor rgb="FF${style.fillRgb}"/>`;
    const bgXml = style.fillTheme
      ? `<bgColor indexed="64"/>`
      : `<bgColor rgb="FF${style.fillRgb}"/>`;
    fills.push(`<fill><patternFill patternType="solid">${fgXml}${bgXml}</patternFill></fill>`);
    fillIndex.set(key, id);
    return id;
  };

  const borderId = (style: CellStyle): number => {
    const edges: Partial<Record<typeof sideNames[number], CellBorder>> = {};
    const details = style.borderDetails;
    if (details) {
      for (const side of sideNames) if (details[side]) edges[side] = details[side]!;
    } else if (style.borders) {
      for (const side of sideNames) if (style.borders.includes(side[0]!)) edges[side] = { style: 'thin' };
    }
    const diagonal = details?.diagonalUp ?? details?.diagonalDown;
    const key = sideNames.map(side => {
      const pen = edges[side];
      return pen ? pen.style + (pen.rgb ?? '') : '';
    }).join('|') + '|' + (diagonal ? diagonal.style + (diagonal.rgb ?? '') +
      (details?.diagonalUp ? 'u' : '') + (details?.diagonalDown ? 'd' : '') : '');
    if (!key.replaceAll('|', '')) return 0;
    const existing = borderIndex.get(key);
    if (existing !== undefined) return existing;
    const pen = (element: 'left' | 'right' | 'top' | 'bottom') => {
      const edge = edges[element];
      return edge ? `<${element} style="${edge.style}">` +
        (edge.rgb ? `<color rgb="FF${edge.rgb}"/>` : '<color indexed="64"/>') + `</${element}>` :
        `<${element}/>`;
    };
    const id = borders.length;
    borders.push('<border' + (details?.diagonalUp ? ' diagonalUp="1"' : '') +
      (details?.diagonalDown ? ' diagonalDown="1"' : '') + '>' +
      pen('left') + pen('right') + pen('top') + pen('bottom') +
      (diagonal ? `<diagonal style="${diagonal.style}">` +
        (diagonal.rgb ? `<color rgb="FF${diagonal.rgb}"/>` : '<color indexed="64"/>') + '</diagonal>' :
        '<diagonal/>') + '</border>');
    borderIndex.set(key, id);
    return id;
  };

  const alignmentXml = (style: CellStyle): string => {
    const parts: string[] = [];
    if (style.alignment) parts.push(`horizontal="${style.alignment}"`);
    if (style.verticalAlignment) parts.push(`vertical="${style.verticalAlignment}"`);
    if (style.wrap) parts.push('wrapText="1"');
    if (style.textRotation !== undefined && style.textRotation !== 0) {
      parts.push(`textRotation="${style.textRotation === 255 ? 255 :
        style.textRotation < 0 ? 90 - style.textRotation : style.textRotation}"`);
    }
    if (style.indent) parts.push(`indent="${style.indent}"`);
    if (style.shrinkToFit) parts.push('shrinkToFit="1"');
    if (style.readingOrder) parts.push(`readingOrder="${style.readingOrder === 'ltr' ? 1 : 2}"`);
    if (style.justifyLastLine) parts.push('justifyLastLine="1"');
    return parts.length ? `<alignment ${parts.join(' ')}/>` : '';
  };

  const protectionXml = (style: CellStyle): string => {
    const parts: string[] = [];
    if (style.locked === false) parts.push('locked="0"');
    else if (style.locked === true) parts.push('locked="1"');
    if (style.hidden === true) parts.push('hidden="1"');
    return parts.length ? `<protection ${parts.join(' ')}/>` : '';
  };

  const indexOf = (style: CellStyle | undefined): number => {
    if (!style || Object.keys(style).length === 0) return 0;
    const key = JSON.stringify(style);
    const existing = xfIndex.get(key);
    if (existing !== undefined) return existing;
    const numFmtId = style.numberFormat ? numberFormatId(style.numberFormat) : 0;
    const font = fontId(style);
    const fill = fillId(style);
    const border = borderId(style);
    const alignment = alignmentXml(style);
    const protection = protectionXml(style);
    const children = alignment + protection;
    const id = xfs.length;
    xfs.push(`<xf numFmtId="${numFmtId}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"` +
      (numFmtId ? ' applyNumberFormat="1"' : '') + (font ? ' applyFont="1"' : '') +
      (fill ? ' applyFill="1"' : '') + (border ? ' applyBorder="1"' : '') +
      (alignment ? ' applyAlignment="1"' : '') +
      (protection ? ' applyProtection="1"' : '') +
      (style.quotePrefix ? ' quotePrefix="1"' : '') +
      (children ? '>' + children + '</xf>' : '/>'));
    xfIndex.set(key, id);
    return id;
  };

  const dxfIndexOf = (style: CellStyle): number => {
    const normalized = normalizeDxfStyle(style);
    const key = JSON.stringify(normalized);
    const existing = dxfIndex.get(key);
    if (existing !== undefined) return existing;

    const underline = normalized.underlineKind === 'singleAccounting' ? '<u val="singleAccounting"/>' :
      normalized.underlineKind === 'doubleAccounting' ? '<u val="doubleAccounting"/>' :
      normalized.underline ? normalized.doubleUnderline ? '<u val="double"/>' : '<u/>' : '';
    const hasFont = Boolean(normalized.bold || normalized.italic || normalized.strikethrough || underline ||
      normalized.script || normalized.fontFamily || normalized.fontSize !== undefined || normalized.textRgb);
    const dxfFont = hasFont
      ? '<font>' + (normalized.bold ? '<b/>' : '') + (normalized.italic ? '<i/>' : '') +
        (normalized.strikethrough ? '<strike/>' : '') + underline +
        (normalized.script === 'superscript' ? '<vertAlign val="superscript"/>' :
          normalized.script === 'subscript' ? '<vertAlign val="subscript"/>' : '') +
        (normalized.fontSize !== undefined ? `<sz val="${normalized.fontSize}"/>` : '') +
        (normalized.textRgb ? `<color rgb="FF${normalized.textRgb}"/>` : '') +
        (normalized.fontFamily ? `<name val="${escapeAttribute(normalized.fontFamily)}"/>` : '') + '</font>'
      : '';
    const dxfNumFmt = normalized.numberFormat
      ? `<numFmt numFmtId="0" formatCode="${escapeAttribute(normalized.numberFormat)}"/>`
      : '';
    let dxfFill = '';
    const details = normalized.fillDetails;
    if (details?.shading) {
      dxfFill = gradientFill(normalized.fillRgb ?? 'FFFFFF', details.gradientRgb ?? 'FFFFFF',
        details.shading as FillShading, details.variant ?? 0);
    } else if (details && details.pattern !== 'none') {
      dxfFill = `<fill><patternFill patternType="${details.pattern}">` +
        `<fgColor rgb="FF${details.patternRgb ?? '000000'}"/>` +
        `<bgColor rgb="FF${normalized.fillRgb ?? 'FFFFFF'}"/></patternFill></fill>`;
    } else if (normalized.fillRgb) {
      dxfFill = `<fill><patternFill patternType="solid"><fgColor rgb="FF${normalized.fillRgb}"/>` +
        `<bgColor rgb="FF${normalized.fillRgb}"/></patternFill></fill>`;
    }
    const edges: Partial<Record<typeof sideNames[number], CellBorder>> = {};
    if (normalized.borderDetails) {
      for (const side of sideNames) if (normalized.borderDetails[side]) edges[side] = normalized.borderDetails[side]!;
    } else if (normalized.borders) {
      for (const side of sideNames) if (normalized.borders.includes(side[0]!)) edges[side] = { style: 'thin' };
    }
    const diagonal = normalized.borderDetails?.diagonalUp ?? normalized.borderDetails?.diagonalDown;
    const hasBorder = Boolean(edges.left || edges.right || edges.top || edges.bottom || diagonal);
    const dxfPen = (el: 'left' | 'right' | 'top' | 'bottom') => {
      const edge = edges[el];
      return edge ? `<${el} style="${edge.style}">` +
        (edge.rgb ? `<color rgb="FF${edge.rgb}"/>` : '<color indexed="64"/>') + `</${el}>` : `<${el}/>`;
    };
    const dxfBorder = hasBorder
      ? '<border' + (normalized.borderDetails?.diagonalUp ? ' diagonalUp="1"' : '') +
        (normalized.borderDetails?.diagonalDown ? ' diagonalDown="1"' : '') + '>' +
        dxfPen('left') + dxfPen('right') + dxfPen('top') + dxfPen('bottom') +
        (diagonal ? `<diagonal style="${diagonal.style}">` +
          (diagonal.rgb ? `<color rgb="FF${diagonal.rgb}"/>` : '<color indexed="64"/>') + '</diagonal>' : '<diagonal/>') +
        '</border>'
      : '';

    const id = dxfs.length;
    dxfs.push(`<dxf>${dxfFont}${dxfNumFmt}${dxfFill}${dxfBorder}</dxf>`);
    dxfIndex.set(key, id);
    return id;
  };

  const registerTableStyles = (
    customTableStyles?: readonly CustomTableStyle[],
    defaultTableStyle?: TableStyleId,
    customPivotStyles?: readonly CustomPivotStyle[],
    defaultPivotStyle?: PivotStyleId,
  ): void => {
    const customs = customTableStyles ?? [];
    const pivotCustoms = customPivotStyles ?? [];
    if (customs.length === 0 && pivotCustoms.length === 0 && !defaultTableStyle && !defaultPivotStyle) {
      tableStylesXml = '';
      return;
    }
    const entries: string[] = [];
    const serializeElements = (
      keys: readonly string[],
      elements: Readonly<Record<string, TableElementFormat | undefined>>,
      mapType?: (key: string) => string,
    ): string[] => {
      const elXmls: string[] = [];
      const emittedTypes = new Set<string>();
      for (const key of keys) {
        const fmt = elements[key];
        if (!fmt) continue;
        const xmlType = mapType ? mapType(key) : key;
        if (emittedTypes.has(xmlType)) continue;
        emittedTypes.add(xmlType);
        const borderSpec = fmt.borderOuter
          ? {
            top: { style: 'thin' as const, ...(fmt.borderRgb ? { rgb: fmt.borderRgb } : {}) },
            bottom: { style: 'thin' as const, ...(fmt.borderRgb ? { rgb: fmt.borderRgb } : {}) },
            left: { style: 'thin' as const, ...(fmt.borderRgb ? { rgb: fmt.borderRgb } : {}) },
            right: { style: 'thin' as const, ...(fmt.borderRgb ? { rgb: fmt.borderRgb } : {}) },
          }
          : undefined;
        const dxfCellStyle: CellStyle = {
          ...(fmt.fillRgb ? { fillRgb: fmt.fillRgb } : {}),
          ...(fmt.fillDetails ? { fillDetails: fmt.fillDetails } : {}),
          ...(fmt.textRgb ? { textRgb: fmt.textRgb } : {}),
          ...(fmt.bold !== undefined ? { bold: fmt.bold } : {}),
          ...(fmt.italic !== undefined ? { italic: fmt.italic } : {}),
          ...(fmt.underline !== undefined ? { underline: fmt.underline } : {}),
          ...(fmt.strikethrough !== undefined ? { strikethrough: fmt.strikethrough } : {}),
          ...(borderSpec ? { borderDetails: borderSpec } : {}),
        };
        const hasDxf = Object.keys(dxfCellStyle).length > 0;
        const dxfAttr = hasDxf ? ` dxfId="${dxfIndexOf(dxfCellStyle)}"` : '';
        const sizeAttr = fmt.stripeSize !== undefined ? ` size="${fmt.stripeSize}"` : '';
        elXmls.push(`<tableStyleElement type="${xmlType}"${sizeAttr}${dxfAttr}/>`);
      }
      return elXmls;
    };
    for (const cs of customs) {
      const elXmls = serializeElements(tableStyleElementKeys, cs.elements);
      entries.push(`<tableStyle name="${escapeAttribute(cs.name)}" pivot="0" count="${elXmls.length}">${elXmls.join('')}</tableStyle>`);
    }
    for (const ps of pivotCustoms) {
      // ECMA-376 §18.18.77 ST_TableStyleType has no "grandTotalColumn"; Excel uses "lastColumn".
      const elXmls = serializeElements(
        pivotStyleElementKeys,
        ps.elements,
        key => key === 'grandTotalColumn' ? 'lastColumn' : key,
      );
      entries.push(`<tableStyle name="${escapeAttribute(ps.name)}" pivot="1" table="0" count="${elXmls.length}">${elXmls.join('')}</tableStyle>`);
    }
    const defName = defaultTableStyle
      ? (defaultTableStyle.startsWith('CustomTableStyle_')
        ? (customs.find(c => c.id === defaultTableStyle)?.name ?? 'TableStyleMedium2')
        : defaultTableStyle === 'None' ? '' : defaultTableStyle)
      : 'TableStyleMedium2';
    const defPivotName = defaultPivotStyle
      ? (defaultPivotStyle.startsWith('CustomPivotStyle_')
        ? (pivotCustoms.find(c => c.id === defaultPivotStyle)?.name ?? 'PivotStyleLight16')
        : defaultPivotStyle.startsWith('CustomTableStyle_')
          ? (customs.find(c => c.id === defaultPivotStyle)?.name ?? 'PivotStyleLight16')
          : defaultPivotStyle === 'None' ? '' : defaultPivotStyle)
      : 'PivotStyleLight16';
    tableStylesXml =
      `<tableStyles count="${entries.length}" defaultTableStyle="${escapeAttribute(defName)}" defaultPivotStyle="${escapeAttribute(defPivotName)}">` +
      entries.join('') +
      '</tableStyles>';
  };

  const registerCellStyles = (customCellStyles?: readonly CustomCellStyle[]): void => {
    cellStyleXfs.length = 1;
    cellStyles.length = 1;
    for (const cs of customCellStyles ?? []) {
      const style = cs.style;
      const numFmtId = cs.includeNumber !== false && style.numberFormat ? numberFormatId(style.numberFormat) : 0;
      const font = cs.includeFont !== false ? fontId(style) : 0;
      const fill = cs.includeFill !== false ? fillId(style) : 0;
      const border = cs.includeBorder !== false ? borderId(style) : 0;
      const alignment = cs.includeAlignment !== false ? alignmentXml(style) : '';
      const protection = cs.includeProtection !== false ? protectionXml(style) : '';
      const applyAttrs =
        (cs.includeNumber === false ? ' applyNumberFormat="0"' : numFmtId ? ' applyNumberFormat="1"' : '') +
        (cs.includeFont === false ? ' applyFont="0"' : font ? ' applyFont="1"' : '') +
        (cs.includeFill === false ? ' applyFill="0"' : fill ? ' applyFill="1"' : '') +
        (cs.includeBorder === false ? ' applyBorder="0"' : border ? ' applyBorder="1"' : '') +
        (cs.includeAlignment === false ? ' applyAlignment="0"' : alignment ? ' applyAlignment="1"' : '') +
        (cs.includeProtection === false ? ' applyProtection="0"' : protection ? ' applyProtection="1"' : '');
      const children = alignment + protection;
      const xfIdx = cellStyleXfs.length;
      cellStyleXfs.push(
        `<xf numFmtId="${numFmtId}" fontId="${font}" fillId="${fill}" borderId="${border}"${applyAttrs}` +
        (children ? `>${children}</xf>` : '/>'),
      );
      cellStyles.push(`<cellStyle name="${escapeAttribute(cs.name)}" xfId="${xfIdx}"/>`);
    }
  };

  const toXml = (): string => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<styleSheet xmlns="${'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}">` +
    (numFmts.length ? `<numFmts count="${numFmts.length}">${numFmts.join('')}</numFmts>` : '') +
    `<fonts count="${fonts.length}">${fonts.join('')}</fonts>` +
    `<fills count="${fills.length}">${fills.join('')}</fills>` +
    `<borders count="${borders.length}">${borders.join('')}</borders>` +
    `<cellStyleXfs count="${cellStyleXfs.length}">${cellStyleXfs.join('')}</cellStyleXfs>` +
    `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>` +
    `<cellStyles count="${cellStyles.length}">${cellStyles.join('')}</cellStyles>` +
    (dxfs.length ? `<dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs>` : '') +
    tableStylesXml +
    '</styleSheet>';
  const numberFormatIdOf = (format: string | undefined): number =>
    !format || format === 'General' ? 0 : numberFormatId(format);
  return { indexOf, dxfIndexOf, numberFormatIdOf, registerTableStyles, registerCellStyles, toXml };
}

/** Desktop XlsxGradients.GradientXml: standard fill XML for the supported shading styles. */
function gradientFill(firstRgb: string, secondRgb: string, shading: FillShading, variant: number): string {
  let attributes: string;
  if (shading === 'corner' || shading === 'center') {
    const x = shading === 'center' ? (variant >= 2 ? .25 : .5) : variant % 2;
    const y = shading === 'center' ? x : Math.floor(variant / 2);
    attributes = `type="path" left="${x}" right="${x}" top="${y}" bottom="${y}"`;
  } else {
    const base = shading === 'horizontal' ? 90 : shading === 'vertical' ? 0 : shading === 'diagonalDown' ? 45 : 135;
    attributes = `degree="${base + (variant % 2) * 180}"`;
  }
  let first = firstRgb;
  let second = secondRgb;
  if (shading === 'center' && variant % 2 === 1) [first, second] = [second, first];
  const stop = (position: string, rgb: string) =>
    `<stop position="${position}"><color rgb="FF${rgb}"/></stop>`;
  const stops = shading !== 'corner' && shading !== 'center' && variant >= 2
    ? stop('0', first) + stop('.5', second) + stop('1', first)
    : stop('0', first) + stop('1', second);
  return `<fill><gradientFill ${attributes}>${stops}</gradientFill></fill>`;
}
