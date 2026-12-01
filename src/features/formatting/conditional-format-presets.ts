import type { ConditionalFormatRuleInput } from '../../application/conditional-format-commands';
import {
  defaultIconSetThresholds,
  type ColorScaleStop,
  type DataBarFillType,
  type IconSetName,
} from '../../core/conditional-format';
import { findCell, type CellExtent, type CellStyle, type Coordinate, type SheetDocument } from '../../core/workbook';

export type QuickConditionalFormatKind =
  | 'greaterThan'
  | 'lessThan'
  | 'between'
  | 'equalTo'
  | 'textContains'
  | 'dateOccurring'
  | 'duplicateValues'
  | 'top10Items'
  | 'top10Percent'
  | 'bottom10Items'
  | 'bottom10Percent'
  | 'aboveAverage'
  | 'belowAverage';

export interface QuickFormatStylePreset {
  readonly id: string;
  readonly label: string;
  readonly dxf: CellStyle;
}

export const CUSTOM_FORMAT_PRESET_ID = 'custom';

export const quickFormatStylePresets: readonly QuickFormatStylePreset[] = Object.freeze([
  {
    id: 'lightRedFillDarkRedText',
    label: 'Light Red Fill with Dark Red Text',
    dxf: { fillRgb: 'FFC7CE', textRgb: '9C0006' },
  },
  {
    id: 'yellowFillDarkYellowText',
    label: 'Yellow Fill with Dark Yellow Text',
    dxf: { fillRgb: 'FFEB9C', textRgb: '9C6500' },
  },
  {
    id: 'greenFillDarkGreenText',
    label: 'Green Fill with Dark Green Text',
    dxf: { fillRgb: 'C6EFCE', textRgb: '006100' },
  },
  {
    id: 'lightRedFill',
    label: 'Light Red Fill',
    dxf: { fillRgb: 'FFC7CE' },
  },
  {
    id: 'redText',
    label: 'Red Text',
    dxf: { textRgb: '9C0006' },
  },
  {
    id: 'redBorder',
    label: 'Red Border',
    dxf: {
      borderDetails: {
        top: { style: 'thin', rgb: 'FF0000' },
        right: { style: 'thin', rgb: 'FF0000' },
        bottom: { style: 'thin', rgb: 'FF0000' },
        left: { style: 'thin', rgb: 'FF0000' },
      },
    },
  },
]);

export interface DataBarPreset {
  readonly id: string;
  readonly label: string;
  readonly color: string;
  readonly fillType: DataBarFillType;
}

const dataBarColors: readonly { readonly name: string; readonly color: string }[] = [
  { name: 'Blue', color: '638EC6' },
  { name: 'Green', color: '63C384' },
  { name: 'Red', color: 'FF555A' },
  { name: 'Orange', color: 'FFB628' },
  { name: 'Light Blue', color: '008AEF' },
  { name: 'Purple', color: 'D6007B' },
];

export const dataBarPresets: readonly DataBarPreset[] = Object.freeze([
  ...dataBarColors.map(c => ({
    id: `gradient-${c.color}`,
    label: `${c.name} Data Bar (Gradient Fill)`,
    color: c.color,
    fillType: 'gradient' as const,
  })),
  ...dataBarColors.map(c => ({
    id: `solid-${c.color}`,
    label: `${c.name} Data Bar (Solid Fill)`,
    color: c.color,
    fillType: 'solid' as const,
  })),
]);

export interface ColorScalePreset {
  readonly id: string;
  readonly label: string;
  readonly stops:
    | readonly [ColorScaleStop, ColorScaleStop]
    | readonly [ColorScaleStop, ColorScaleStop, ColorScaleStop];
}

export const colorScalePresets: readonly ColorScalePreset[] = Object.freeze([
  {
    id: 'gyr',
    label: 'Green - Yellow - Red Color Scale',
    stops: [
      { type: 'min', color: 'F8696B' },
      { type: 'percentile', value: '50', color: 'FFEB84' },
      { type: 'max', color: '63BE7B' },
    ],
  },
  {
    id: 'ryg',
    label: 'Red - Yellow - Green Color Scale',
    stops: [
      { type: 'min', color: '63BE7B' },
      { type: 'percentile', value: '50', color: 'FFEB84' },
      { type: 'max', color: 'F8696B' },
    ],
  },
  {
    id: 'gwr',
    label: 'Green - White - Red Color Scale',
    stops: [
      { type: 'min', color: 'F8696B' },
      { type: 'percentile', value: '50', color: 'FCFCFF' },
      { type: 'max', color: '63BE7B' },
    ],
  },
  {
    id: 'rwg',
    label: 'Red - White - Green Color Scale',
    stops: [
      { type: 'min', color: '63BE7B' },
      { type: 'percentile', value: '50', color: 'FCFCFF' },
      { type: 'max', color: 'F8696B' },
    ],
  },
  {
    id: 'bwr',
    label: 'Blue - White - Red Color Scale',
    stops: [
      { type: 'min', color: 'F8696B' },
      { type: 'percentile', value: '50', color: 'FCFCFF' },
      { type: 'max', color: '5A8AC6' },
    ],
  },
  {
    id: 'rwb',
    label: 'Red - White - Blue Color Scale',
    stops: [
      { type: 'min', color: '5A8AC6' },
      { type: 'percentile', value: '50', color: 'FCFCFF' },
      { type: 'max', color: 'F8696B' },
    ],
  },
  {
    id: 'wr',
    label: 'White - Red Color Scale',
    stops: [
      { type: 'min', color: 'F8696B' },
      { type: 'max', color: 'FCFCFF' },
    ],
  },
  {
    id: 'rw',
    label: 'Red - White Color Scale',
    stops: [
      { type: 'min', color: 'FCFCFF' },
      { type: 'max', color: 'F8696B' },
    ],
  },
  {
    id: 'gw',
    label: 'Green - White Color Scale',
    stops: [
      { type: 'min', color: 'FCFCFF' },
      { type: 'max', color: '63BE7B' },
    ],
  },
  {
    id: 'wg',
    label: 'White - Green Color Scale',
    stops: [
      { type: 'min', color: '63BE7B' },
      { type: 'max', color: 'FCFCFF' },
    ],
  },
  {
    id: 'gy',
    label: 'Green - Yellow Color Scale',
    stops: [
      { type: 'min', color: 'FFEB84' },
      { type: 'max', color: '63BE7B' },
    ],
  },
  {
    id: 'yg',
    label: 'Yellow - Green Color Scale',
    stops: [
      { type: 'min', color: '63BE7B' },
      { type: 'max', color: 'FFEB84' },
    ],
  },
]);

export interface IconSetPreset {
  readonly iconSet: IconSetName;
  readonly label: string;
  readonly group: 'Directional' | 'Shapes' | 'Indicators' | 'Ratings';
}

export const iconSetPresets: readonly IconSetPreset[] = Object.freeze([
  // Directional
  { iconSet: '3Arrows', label: '3 Arrows (Colored)', group: 'Directional' },
  { iconSet: '3ArrowsGray', label: '3 Arrows (Gray)', group: 'Directional' },
  { iconSet: '3Triangles', label: '3 Triangles', group: 'Directional' },
  { iconSet: '4Arrows', label: '4 Arrows (Colored)', group: 'Directional' },
  { iconSet: '4ArrowsGray', label: '4 Arrows (Gray)', group: 'Directional' },
  { iconSet: '5Arrows', label: '5 Arrows (Colored)', group: 'Directional' },
  { iconSet: '5ArrowsGray', label: '5 Arrows (Gray)', group: 'Directional' },
  // Shapes
  { iconSet: '3TrafficLights1', label: '3 Traffic Lights (Unrimmed)', group: 'Shapes' },
  { iconSet: '3TrafficLights2', label: '3 Traffic Lights (Rimmed)', group: 'Shapes' },
  { iconSet: '3Signs', label: '3 Signs', group: 'Shapes' },
  { iconSet: '4TrafficLights', label: '4 Traffic Lights', group: 'Shapes' },
  { iconSet: '4RedToBlack', label: 'Red to Black', group: 'Shapes' },
  // Indicators
  { iconSet: '3Symbols', label: '3 Symbols (Circled)', group: 'Indicators' },
  { iconSet: '3Symbols2', label: '3 Symbols (Uncircled)', group: 'Indicators' },
  { iconSet: '3Flags', label: '3 Flags', group: 'Indicators' },
  // Ratings
  { iconSet: '3Stars', label: '3 Stars', group: 'Ratings' },
  { iconSet: '4Rating', label: '4 Ratings', group: 'Ratings' },
  { iconSet: '5Quarters', label: '5 Quarters', group: 'Ratings' },
  { iconSet: '5Rating', label: '5 Ratings', group: 'Ratings' },
  { iconSet: '5Boxes', label: '5 Boxes', group: 'Ratings' },
]);

export function buildDataBarRuleInput(
  preset: DataBarPreset,
  appliesTo: readonly CellExtent[],
): ConditionalFormatRuleInput {
  return {
    kind: 'dataBar',
    appliesTo,
    min: { type: 'autoMin' },
    max: { type: 'autoMax' },
    color: preset.color,
    fillType: preset.fillType,
    negativeColor: 'FF0000',
    axisPosition: 'automatic',
  };
}

export function buildColorScaleRuleInput(
  preset: ColorScalePreset,
  appliesTo: readonly CellExtent[],
): ConditionalFormatRuleInput {
  return {
    kind: 'colorScale',
    appliesTo,
    stops: preset.stops,
  };
}

export function buildIconSetRuleInput(
  iconSet: IconSetName,
  appliesTo: readonly CellExtent[],
): ConditionalFormatRuleInput {
  return {
    kind: 'iconSet',
    appliesTo,
    iconSet,
    thresholds: defaultIconSetThresholds(iconSet),
  };
}

export interface QuickThresholdDefaults {
  readonly midpoint: string;
  readonly lowQuartile: string;
  readonly highQuartile: string;
  readonly anchorText: string;
  readonly hasNumbers: boolean;
}

export function computeQuickThresholdDefaults(
  sheet: SheetDocument,
  areas: readonly CellExtent[],
  anchor: Coordinate,
): QuickThresholdDefaults {
  const nums: number[] = [];
  for (const cell of sheet.cells) {
    const inAreas = areas.some(
      a => cell.row >= a.row && cell.row < a.row + a.rows && cell.column >= a.column && cell.column < a.column + a.columns,
    );
    if (!inAreas) continue;
    if (cell.content.kind === 'number' && Number.isFinite(cell.content.value)) {
      nums.push(cell.content.value);
    } else if (cell.content.kind === 'formula' && cell.cache?.kind === 'number' && Number.isFinite(cell.cache.value)) {
      nums.push(cell.cache.value);
    }
  }
  const anchorCell = findCell(sheet, anchor);
  let anchorText = '';
  if (anchorCell) {
    if (anchorCell.content.kind === 'text') anchorText = anchorCell.content.value;
    else if (anchorCell.content.kind === 'number') anchorText = String(anchorCell.content.value);
    else if (anchorCell.content.kind === 'formula' && anchorCell.cache && anchorCell.cache.kind !== 'error') {
      anchorText = String(anchorCell.cache.value);
    }
  }
  if (nums.length === 0) {
    return { midpoint: '0', lowQuartile: '0', highQuartile: '10', anchorText, hasNumbers: false };
  }
  nums.sort((a, b) => a - b);
  const min = nums[0]!;
  const max = nums[nums.length - 1]!;
  const formatNum = (v: number) => String(Math.round(v * 100) / 100);
  return {
    midpoint: formatNum((min + max) / 2),
    lowQuartile: formatNum(min + (max - min) * 0.25),
    highQuartile: formatNum(min + (max - min) * 0.75),
    anchorText,
    hasNumbers: true,
  };
}
