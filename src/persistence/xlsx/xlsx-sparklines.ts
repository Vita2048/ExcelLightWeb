import type { Element } from '@xmldom/xmldom';
import { columnLetters, parseFormula, referenceBox } from '../../core/formula-references';
import {
  normalizeSparklineFormula,
  sparklineAxisScaleTypes,
  sparklineEmptyCellModes,
  sparklineLimits,
  sparklineTypes,
  type SparklineAxisScaleType,
  type SparklineColorKey,
  type SparklineColors,
  type SparklineEmptyCellMode,
  type SparklineGroup,
  type SparklineItem,
  type SparklineType,
} from '../../core/sparkline';
import { cellKey, documentLimits, isCoordinate, type Coordinate, type IdFactory, type SheetDocument } from '../../core/workbook';
import { x14Namespace, xmNamespace } from './xlsx-conditional-formats';
import { addXlfnPrefixes, stripXlfnPrefixes } from './xlsx-formulas';
import { exchangeCodes, XlsxReport } from './xlsx-report';
import { attr, childElements, escapeAttribute, escapeText, firstChild, isTruthyAttribute, textOf } from './xlsx-xml';

export const sparklineX14ExtensionUri = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}';

const sparklineTypeSet = new Set<string>(sparklineTypes);
const emptyCellModeSet = new Set<string>(sparklineEmptyCellModes);
const axisScaleTypeSet = new Set<string>(sparklineAxisScaleTypes);

/** Standard Office theme colors (lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink). */
const officeThemePalette: readonly string[] = Object.freeze([
  'FFFFFF',
  '000000',
  'E7E6E6',
  '44546A',
  '4472C4',
  'ED7D31',
  'A5A5A5',
  'FFC000',
  '5B9BD5',
  '70AD47',
  '0563C1',
  '954F72',
]);

const colorElementMap: readonly (readonly [elementName: string, key: SparklineColorKey])[] = [
  ['colorSeries', 'series'],
  ['colorNegative', 'negative'],
  ['colorAxis', 'axis'],
  ['colorMarkers', 'markers'],
  ['colorFirst', 'first'],
  ['colorLast', 'last'],
  ['colorHigh', 'high'],
  ['colorLow', 'low'],
];

function hueToRgb(p: number, q: number, tInput: number): number {
  let t = tInput;
  if (t < 0) t += 1;
  if (t > 1) t -= 1;
  if (t < 1 / 6) return p + (q - p) * 6 * t;
  if (t < 1 / 2) return q;
  if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
  return p;
}

/** Applies an OOXML HLS luminance tint (-1..1) to a 6-digit RGB hex string. */
function applyOoxmlTint(hex: string, tint: number): string {
  if (!Number.isFinite(tint) || tint === 0) return hex;
  const r = Number.parseInt(hex.slice(0, 2), 16) / 255;
  const g = Number.parseInt(hex.slice(2, 4), 16) / 255;
  const b = Number.parseInt(hex.slice(4, 6), 16) / 255;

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

function readSparklineColor(element: Element | undefined, report: XlsxReport): string | undefined {
  if (!element) return undefined;
  const rgb = attr(element, 'rgb');
  if (rgb) {
    const match = /^(?:[0-9a-fA-F]{2})?([0-9a-fA-F]{6})$/u.exec(rgb.trim());
    if (match?.[1]) return match[1].toUpperCase();
    report.add(exchangeCodes.sparklines, 'Unsupported sparkline RGB color format was omitted.');
    return undefined;
  }
  const themeAttr = attr(element, 'theme');
  if (themeAttr !== undefined) {
    const idx = Number(themeAttr);
    const base = Number.isInteger(idx) && idx >= 0 && idx < officeThemePalette.length
      ? officeThemePalette[idx]
      : undefined;
    if (!base) {
      report.add(exchangeCodes.sparklines, 'Unsupported sparkline theme color index was omitted.');
      return undefined;
    }
    const tintAttr = attr(element, 'tint');
    if (tintAttr !== undefined) {
      const tint = Number(tintAttr);
      if (Number.isFinite(tint)) return applyOoxmlTint(base, tint);
    }
    return base;
  }
  return undefined;
}

function parseSingleCellSqref(raw: string | undefined): Coordinate | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim();
  if (!trimmed) return undefined;
  const bang = trimmed.lastIndexOf('!');
  const body = (bang >= 0 ? trimmed.slice(bang + 1) : trimmed).trim();
  const source = `=${body}`;
  let parsed: ReturnType<typeof parseFormula> | undefined;
  try {
    parsed = parseFormula(source);
  } catch {
    return undefined;
  }
  const ref = parsed.expression.kind === 'reference' ? parsed.expression.reference : undefined;
  if (!ref || ref.first.row === undefined || ref.first.column === undefined) return undefined;
  if (source.slice(1, ref.start).trim() !== '' || source.slice(ref.end).trim() !== '') return undefined;
  const box = referenceBox(ref);
  if (box.top !== box.bottom || box.left !== box.right) return undefined;
  const point: Coordinate = { row: box.top, column: box.left };
  return isCoordinate(point) ? point : undefined;
}

function readSparklineFormulaText(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const normalized = normalizeSparklineFormula(stripXlfnPrefixes(raw));
  if (!normalized || normalized.length > documentLimits.formulaLength) return undefined;
  return normalized;
}

function readFiniteAttr(element: Element, name: string): number | undefined {
  const raw = attr(element, name);
  if (raw === undefined) return undefined;
  const value = Number(raw);
  return Number.isFinite(value) ? value : undefined;
}

/** Reads `<x14:sparklineGroups>` from worksheet `<extLst>` blocks. */
export function readSheetSparklines(
  sheetRoot: Element,
  makeId: IdFactory,
  report: XlsxReport,
): readonly SparklineGroup[] {
  const extLst = firstChild(sheetRoot, 'extLst');
  if (!extLst) return [];

  const groups: SparklineGroup[] = [];
  const usedLocations = new Set<number>();
  const targetUri = sparklineX14ExtensionUri.toLowerCase();

  for (const ext of childElements(extLst, 'ext')) {
    const uri = attr(ext, 'uri')?.trim().toLowerCase();
    if (uri !== targetUri) continue;
    const container = firstChild(ext, 'sparklineGroups');
    if (!container) continue;

    for (const groupEl of childElements(container, 'sparklineGroup')) {
      if (groups.length >= sparklineLimits.groupsPerSheet) {
        report.add(exchangeCodes.sparklines, 'Sparkline groups exceeded the worksheet limit and remaining groups were omitted.');
        return groups;
      }

      const rawType = attr(groupEl, 'type');
      let type: SparklineType = 'line';
      if (rawType !== undefined) {
        if (sparklineTypeSet.has(rawType)) {
          type = rawType as SparklineType;
        } else {
          report.add(exchangeCodes.sparklines, 'Unsupported sparkline type defaulted to Line.');
        }
      }

      const rawEmpty = attr(groupEl, 'displayEmptyCellsAs');
      let displayEmptyCellsAs: SparklineEmptyCellMode | undefined;
      if (rawEmpty !== undefined) {
        if (emptyCellModeSet.has(rawEmpty)) {
          displayEmptyCellsAs = rawEmpty as SparklineEmptyCellMode;
        } else {
          report.add(exchangeCodes.sparklines, 'Unsupported sparkline empty-cell mode used default Gaps.');
        }
      }

      let lineWeight: number | undefined;
      const rawWeight = attr(groupEl, 'lineWeight');
      if (rawWeight !== undefined) {
        const parsed = Number(rawWeight);
        if (Number.isFinite(parsed)) {
          const clamped = Math.max(sparklineLimits.minLineWeight, Math.min(sparklineLimits.maxLineWeight, parsed));
          if (clamped !== parsed) {
            report.add(exchangeCodes.sparklines, 'Sparkline lineWeight was clamped to the supported range.');
          }
          lineWeight = clamped;
        } else {
          report.add(exchangeCodes.sparklines, 'Invalid sparkline lineWeight used default weight.');
        }
      }

      const rawMinAxis = attr(groupEl, 'minAxisType');
      let minAxisType: SparklineAxisScaleType | undefined;
      if (rawMinAxis !== undefined) {
        if (axisScaleTypeSet.has(rawMinAxis)) {
          minAxisType = rawMinAxis as SparklineAxisScaleType;
        } else {
          report.add(exchangeCodes.sparklines, 'Unsupported vertical minimum axis mode used Automatic.');
        }
      }

      const rawMaxAxis = attr(groupEl, 'maxAxisType');
      let maxAxisType: SparklineAxisScaleType | undefined;
      if (rawMaxAxis !== undefined) {
        if (axisScaleTypeSet.has(rawMaxAxis)) {
          maxAxisType = rawMaxAxis as SparklineAxisScaleType;
        } else {
          report.add(exchangeCodes.sparklines, 'Unsupported vertical maximum axis mode used Automatic.');
        }
      }

      let manualMin = minAxisType === 'custom' ? readFiniteAttr(groupEl, 'manualMin') : undefined;
      if (minAxisType === 'custom' && manualMin === undefined) {
        minAxisType = undefined;
        report.add(exchangeCodes.sparklines, 'Custom vertical minimum axis lacked a valid number and used Automatic.');
      }

      let manualMax = maxAxisType === 'custom' ? readFiniteAttr(groupEl, 'manualMax') : undefined;
      if (maxAxisType === 'custom' && manualMax === undefined) {
        maxAxisType = undefined;
        report.add(exchangeCodes.sparklines, 'Custom vertical maximum axis lacked a valid number and used Automatic.');
      }

      const dateAxis = isTruthyAttribute(groupEl, 'dateAxis');
      const rawDateRange = readSparklineFormulaText(textOf(firstChild(groupEl, 'f')));
      if (dateAxis && !rawDateRange) {
        report.add(exchangeCodes.sparklines, 'Date axis sparkline lacked a valid date range formula.');
      }

      const parsedColors: Partial<Record<SparklineColorKey, string>> = {};
      let hasColor = false;
      for (const [elName, key] of colorElementMap) {
        const hex = readSparklineColor(firstChild(groupEl, elName), report);
        if (hex) {
          parsedColors[key] = hex;
          hasColor = true;
        }
      }

      const itemsContainer = firstChild(groupEl, 'sparklines');
      const items: SparklineItem[] = [];
      if (itemsContainer) {
        for (const itemEl of childElements(itemsContainer, 'sparkline')) {
          if (items.length >= sparklineLimits.itemsPerGroup) {
            report.add(exchangeCodes.sparklines, 'Sparkline items exceeded the per-group limit and trailing items were omitted.');
            break;
          }
          const formula = readSparklineFormulaText(textOf(firstChild(itemEl, 'f')));
          const location = parseSingleCellSqref(textOf(firstChild(itemEl, 'sqref')));
          if (!formula || !location) {
            report.add(exchangeCodes.sparklines, 'Malformed or out-of-bounds sparkline entries were omitted.');
            continue;
          }
          const key = cellKey(location);
          if (usedLocations.has(key)) {
            report.add(exchangeCodes.sparklines, 'Duplicate sparkline location entries were omitted.');
            continue;
          }
          usedLocations.add(key);
          items.push({ location, formula });
        }
      }

      if (items.length === 0) {
        report.add(exchangeCodes.sparklines, 'Empty or invalid sparkline groups were omitted.');
        continue;
      }

      groups.push({
        id: makeId(),
        type,
        sparklines: items,
        ...(lineWeight !== undefined ? { lineWeight } : {}),
        ...(displayEmptyCellsAs !== undefined && displayEmptyCellsAs !== 'gap' ? { displayEmptyCellsAs } : {}),
        ...(isTruthyAttribute(groupEl, 'displayHidden') ? { displayHidden: true } : {}),
        ...(isTruthyAttribute(groupEl, 'rightToLeft') ? { rightToLeft: true } : {}),
        ...(isTruthyAttribute(groupEl, 'displayXAxis') ? { displayXAxis: true } : {}),
        ...(isTruthyAttribute(groupEl, 'markers') ? { markers: true } : {}),
        ...(isTruthyAttribute(groupEl, 'high') ? { high: true } : {}),
        ...(isTruthyAttribute(groupEl, 'low') ? { low: true } : {}),
        ...(isTruthyAttribute(groupEl, 'first') ? { first: true } : {}),
        ...(isTruthyAttribute(groupEl, 'last') ? { last: true } : {}),
        ...(isTruthyAttribute(groupEl, 'negative') ? { negative: true } : {}),
        ...(dateAxis ? { dateAxis: true } : {}),
        ...(dateAxis && rawDateRange ? { dateAxisRange: rawDateRange } : {}),
        ...(minAxisType && minAxisType !== 'individual' ? { minAxisType } : {}),
        ...(maxAxisType && maxAxisType !== 'individual' ? { maxAxisType } : {}),
        ...(manualMin !== undefined ? { manualMin } : {}),
        ...(manualMax !== undefined ? { manualMax } : {}),
        ...(hasColor ? { colors: parsedColors as SparklineColors } : {}),
      });
    }
  }

  return groups;
}

/** Serializes sheet sparkline groups as a bare `<ext>` block ready to merge into worksheet `<extLst>`. */
export function writeSheetSparklines(sheet: SheetDocument): string {
  const groups = sheet.sparklineGroups;
  if (!groups || groups.length === 0) return '';

  const groupXml = groups.map(group => {
    const attrs: string[] = [];
    if (group.type !== 'line') attrs.push(`type="${group.type}"`);
    if (group.displayEmptyCellsAs && group.displayEmptyCellsAs !== 'gap') {
      attrs.push(`displayEmptyCellsAs="${group.displayEmptyCellsAs}"`);
    }
    if (group.displayHidden) attrs.push('displayHidden="1"');
    if (group.rightToLeft) attrs.push('rightToLeft="1"');
    if (group.displayXAxis) attrs.push('displayXAxis="1"');
    if (group.markers) attrs.push('markers="1"');
    if (group.high) attrs.push('high="1"');
    if (group.low) attrs.push('low="1"');
    if (group.first) attrs.push('first="1"');
    if (group.last) attrs.push('last="1"');
    if (group.negative) attrs.push('negative="1"');
    if (group.lineWeight !== undefined) attrs.push(`lineWeight="${escapeAttribute(String(group.lineWeight))}"`);
    if (group.dateAxis) attrs.push('dateAxis="1"');
    if (group.minAxisType && group.minAxisType !== 'individual') {
      attrs.push(`minAxisType="${group.minAxisType}"`);
    }
    if (group.maxAxisType && group.maxAxisType !== 'individual') {
      attrs.push(`maxAxisType="${group.maxAxisType}"`);
    }
    if (group.minAxisType === 'custom' && group.manualMin !== undefined) {
      attrs.push(`manualMin="${escapeAttribute(String(group.manualMin))}"`);
    }
    if (group.maxAxisType === 'custom' && group.manualMax !== undefined) {
      attrs.push(`manualMax="${escapeAttribute(String(group.manualMax))}"`);
    }

    const colorChildren = group.colors
      ? colorElementMap
          .map(([elName, key]) => {
            const hex = group.colors?.[key];
            return hex ? `<x14:${elName} rgb="FF${escapeAttribute(hex)}"/>` : '';
          })
          .join('')
      : '';

    const dateFormulaXml = group.dateAxis && group.dateAxisRange
      ? `<xm:f>${escapeText(addXlfnPrefixes(normalizeSparklineFormula(group.dateAxisRange)))}</xm:f>`
      : '';

    const itemsXml = group.sparklines
      .map(item => {
        const formula = escapeText(addXlfnPrefixes(normalizeSparklineFormula(item.formula)));
        const sqref = `${columnLetters(item.location.column)}${item.location.row}`;
        return `<x14:sparkline><xm:f>${formula}</xm:f><xm:sqref>${sqref}</xm:sqref></x14:sparkline>`;
      })
      .join('');

    const attrStr = attrs.length > 0 ? ' ' + attrs.join(' ') : '';
    return `<x14:sparklineGroup${attrStr}>${colorChildren}${dateFormulaXml}<x14:sparklines>${itemsXml}</x14:sparklines></x14:sparklineGroup>`;
  }).join('');

  return `<ext uri="${sparklineX14ExtensionUri}" xmlns:x14="${x14Namespace}">` +
    `<x14:sparklineGroups xmlns:xm="${xmNamespace}">${groupXml}</x14:sparklineGroups>` +
    '</ext>';
}
