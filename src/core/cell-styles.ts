import type { AppearancePatch } from './formats/appearance';
import { applyThemeTint, defaultWorkbookTheme, type WorkbookTheme } from './theme';
import type { CellFill, CellStyle } from './workbook';

export interface CustomCellStyle {
  readonly id: string;
  readonly name: string;
  readonly style: CellStyle;
  readonly includeNumber?: boolean;
  readonly includeFont?: boolean;
  readonly includeBorder?: boolean;
  readonly includeFill?: boolean;
  readonly includeAlignment?: boolean;
  readonly includeProtection?: boolean;
}

function contrastTextHex(hex: string): string {
  const clean = hex.replace(/^#/u, '');
  if (!/^[0-9a-fA-F]{6}$/u.test(clean)) return '#000000';
  const r = Number.parseInt(clean.slice(0, 2), 16);
  const g = Number.parseInt(clean.slice(2, 4), 16);
  const b = Number.parseInt(clean.slice(4, 6), 16);
  return 0.2126 * r + 0.7152 * g + 0.0722 * b < 145 ? '#FFFFFF' : '#000000';
}

export function customCellStyleToPreset(cs: CustomCellStyle): CellStylePreset {
  const s = cs.style;
  const bg = cs.includeFill !== false && s.fillRgb ? `#${s.fillRgb}` : '#FFFFFF';
  const color = cs.includeFont !== false && s.textRgb ? `#${s.textRgb}` : contrastTextHex(bg);
  const borderColor = cs.includeBorder !== false
    ? s.borderDetails?.bottom?.rgb ?? s.borderDetails?.top?.rgb ?? s.borderDetails?.left?.rgb
    : undefined;
  const patch: AppearancePatch = {
    ...(cs.includeFill !== false ? { fillRgb: s.fillRgb } : {}),
    ...(cs.includeFont !== false ? {
      textRgb: s.textRgb,
      bold: s.bold,
      italic: s.italic,
      underline: s.underline,
      doubleUnderline: s.doubleUnderline,
      strikethrough: s.strikethrough,
      ...(s.fontFamily !== undefined ? { fontFamily: s.fontFamily } : {}),
      ...(s.fontSize !== undefined ? { fontSize: s.fontSize } : {}),
    } : {}),
  };
  return {
    id: cs.id,
    label: cs.name,
    category: 'Good, Bad and Neutral',
    preview: {
      bg,
      color,
      ...(cs.includeFont !== false && s.bold ? { bold: true } : {}),
      ...(cs.includeFont !== false && s.italic ? { italic: true } : {}),
      ...(cs.includeFont !== false && s.underline ? { underline: true } : {}),
      ...(cs.includeFill !== false && s.fillDetails && (s.fillDetails.shading || s.fillDetails.pattern !== 'none')
        ? { fillDetails: s.fillDetails }
        : {}),
      ...(cs.includeBorder !== false && borderColor ? { border: `#${borderColor}` } : {}),
    },
    patch,
    cellStyle: s,
    customStyle: cs,
    ...(cs.includeNumber !== false && s.numberFormat && s.numberFormat !== 'General'
      ? { numberFormat: s.numberFormat }
      : {}),
  };
}

export const cellStyleCategories = [
  'Good, Bad and Neutral',
  'Data and Model',
  'Titles and Headings',
  'Themed Cell Styles',
  'Number Format',
] as const;

export type CellStyleCategory = (typeof cellStyleCategories)[number];

export interface CellStylePreview {
  readonly bg: string;
  readonly color: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly border?: string;
  readonly borderBottom?: string;
  readonly borderTop?: string;
  readonly fontSize?: number;
  readonly fillDetails?: CellFill;
}

export interface CellStylePreset {
  readonly id: string;
  readonly label: string;
  readonly category: CellStyleCategory;
  readonly preview: CellStylePreview;
  readonly patch: AppearancePatch;
  readonly numberFormat?: string;
  readonly cellStyle?: CellStyle;
  readonly customStyle?: CustomCellStyle;
}

export function cellStylePresetToCustomStyle(
  preset: CellStylePreset,
  id: string,
  name: string,
): CustomCellStyle {
  if (preset.customStyle) {
    return {
      ...preset.customStyle,
      id,
      name,
      style: { ...preset.customStyle.style },
    };
  }
  const style: CellStyle = {
    ...(preset.cellStyle ?? {}),
    ...(preset.patch.fillRgb ? { fillRgb: preset.patch.fillRgb } : {}),
    ...(preset.patch.textRgb ? { textRgb: preset.patch.textRgb } : {}),
    ...(preset.patch.bold !== undefined ? { bold: preset.patch.bold } : {}),
    ...(preset.patch.italic !== undefined ? { italic: preset.patch.italic } : {}),
    ...(preset.patch.underline !== undefined ? { underline: preset.patch.underline } : {}),
    ...(preset.patch.doubleUnderline !== undefined ? { doubleUnderline: preset.patch.doubleUnderline } : {}),
    ...(preset.patch.strikethrough !== undefined ? { strikethrough: preset.patch.strikethrough } : {}),
    ...(preset.patch.fontFamily !== undefined ? { fontFamily: preset.patch.fontFamily } : {}),
    ...(preset.patch.fontSize !== undefined ? { fontSize: preset.patch.fontSize } : {}),
    ...(preset.numberFormat ? { numberFormat: preset.numberFormat } : {}),
  };
  return {
    id,
    name,
    style,
    includeNumber: Boolean(preset.numberFormat),
    includeAlignment: false,
    includeFont: true,
    includeBorder: Boolean(style.borderDetails || style.borders),
    includeFill: Boolean(style.fillRgb || style.fillDetails),
    includeProtection: false,
  };
}

interface StaticPresetDef {
  readonly id: string;
  readonly label: string;
  readonly category: CellStyleCategory;
  readonly preview: CellStylePreview;
  readonly patch: AppearancePatch;
  readonly numberFormat?: string;
}

const staticPresets: readonly StaticPresetDef[] = [
  // Good, Bad and Neutral
  {
    id: 'normal',
    label: 'Normal',
    category: 'Good, Bad and Neutral',
    preview: { bg: '#FFFFFF', color: '#000000' },
    patch: {
      fillRgb: undefined,
      textRgb: undefined,
      bold: undefined,
      italic: undefined,
      underline: undefined,
      doubleUnderline: undefined,
      strikethrough: undefined,
      fontSize: 11,
    },
  },
  {
    id: 'bad',
    label: 'Bad',
    category: 'Good, Bad and Neutral',
    preview: { bg: '#FFC7CE', color: '#9C0006' },
    patch: { fillRgb: 'FFC7CE', textRgb: '9C0006', bold: undefined, italic: undefined },
  },
  {
    id: 'good',
    label: 'Good',
    category: 'Good, Bad and Neutral',
    preview: { bg: '#C6EFCE', color: '#006100' },
    patch: { fillRgb: 'C6EFCE', textRgb: '006100', bold: undefined, italic: undefined },
  },
  {
    id: 'neutral',
    label: 'Neutral',
    category: 'Good, Bad and Neutral',
    preview: { bg: '#FFEB9C', color: '#9C5700' },
    patch: { fillRgb: 'FFEB9C', textRgb: '9C5700', bold: undefined, italic: undefined },
  },
  // Data and Model
  {
    id: 'calculation',
    label: 'Calculation',
    category: 'Data and Model',
    preview: { bg: '#F2F2F2', color: '#B25400', bold: true, border: '#7F7F7F' },
    patch: { fillRgb: 'F2F2F2', textRgb: 'B25400', bold: true, italic: undefined },
  },
  {
    id: 'checkCell',
    label: 'Check Cell',
    category: 'Data and Model',
    preview: { bg: '#A5A5A5', color: '#FFFFFF', bold: true, border: '#3F3F3F' },
    patch: { fillRgb: 'A5A5A5', textRgb: 'FFFFFF', bold: true, italic: undefined },
  },
  {
    id: 'explanatory',
    label: 'Explanatory ...',
    category: 'Data and Model',
    preview: { bg: '#FFFFFF', color: '#595959', italic: true },
    patch: { fillRgb: undefined, textRgb: '595959', bold: undefined, italic: true },
  },
  {
    id: 'input',
    label: 'Input',
    category: 'Data and Model',
    preview: { bg: '#FFCC99', color: '#3F3F76', border: '#7F7F7F' },
    patch: { fillRgb: 'FFCC99', textRgb: '3F3F76', bold: undefined, italic: undefined },
  },
  {
    id: 'linkedCell',
    label: 'Linked Cell',
    category: 'Data and Model',
    preview: { bg: '#FFFFFF', color: '#FA7D00', borderBottom: '#FF8001' },
    patch: { fillRgb: undefined, textRgb: 'FA7D00', bold: undefined, italic: undefined },
  },
  {
    id: 'note',
    label: 'Note',
    category: 'Data and Model',
    preview: { bg: '#FFFFCC', color: '#000000', border: '#B2B2B2' },
    patch: { fillRgb: 'FFFFCC', textRgb: '000000', bold: undefined, italic: undefined },
  },
  {
    id: 'output',
    label: 'Output',
    category: 'Data and Model',
    preview: { bg: '#F2F2F2', color: '#3F3F3F', bold: true, border: '#3F3F3F' },
    patch: { fillRgb: 'F2F2F2', textRgb: '3F3F3F', bold: true, italic: undefined },
  },
  {
    id: 'warningText',
    label: 'Warning Text',
    category: 'Data and Model',
    preview: { bg: '#FFFFFF', color: '#FF0000' },
    patch: { fillRgb: undefined, textRgb: 'FF0000', bold: undefined, italic: undefined },
  },
  // Titles and Headings
  {
    id: 'heading1',
    label: 'Heading 1',
    category: 'Titles and Headings',
    preview: { bg: '#FFFFFF', color: '#0E2841', bold: true, fontSize: 13, borderBottom: '#156082' },
    patch: { textRgb: '0E2841', bold: true, fontSize: 15 },
  },
  {
    id: 'heading2',
    label: 'Heading 2',
    category: 'Titles and Headings',
    preview: { bg: '#FFFFFF', color: '#0E2841', bold: true, fontSize: 12, borderBottom: '#65A4C1' },
    patch: { textRgb: '0E2841', bold: true, fontSize: 13 },
  },
  {
    id: 'heading3',
    label: 'Heading 3',
    category: 'Titles and Headings',
    preview: { bg: '#FFFFFF', color: '#0E2841', bold: true, fontSize: 11, borderBottom: '#93C5DF' },
    patch: { textRgb: '0E2841', bold: true, fontSize: 11 },
  },
  {
    id: 'heading4',
    label: 'Heading 4',
    category: 'Titles and Headings',
    preview: { bg: '#FFFFFF', color: '#0E2841', bold: true, fontSize: 11 },
    patch: { textRgb: '0E2841', bold: true, fontSize: 11 },
  },
  {
    id: 'title',
    label: 'Title',
    category: 'Titles and Headings',
    preview: { bg: '#FFFFFF', color: '#0E2841', fontSize: 14 },
    patch: { textRgb: '0E2841', bold: undefined, fontSize: 18 },
  },
  {
    id: 'total',
    label: 'Total',
    category: 'Titles and Headings',
    preview: { bg: '#FFFFFF', color: '#000000', bold: true, borderTop: '#156082', borderBottom: '#156082' },
    patch: { textRgb: '000000', bold: true },
  },
  // Number Format
  {
    id: 'comma',
    label: 'Comma',
    category: 'Number Format',
    preview: { bg: '#FFFFFF', color: '#000000' },
    patch: {},
    numberFormat: '#,##0.00',
  },
  {
    id: 'comma0',
    label: 'Comma [0]',
    category: 'Number Format',
    preview: { bg: '#FFFFFF', color: '#000000' },
    patch: {},
    numberFormat: '#,##0',
  },
  {
    id: 'currency',
    label: 'Currency',
    category: 'Number Format',
    preview: { bg: '#FFFFFF', color: '#000000' },
    patch: {},
    numberFormat: '$#,##0.00',
  },
  {
    id: 'currency0',
    label: 'Currency [0]',
    category: 'Number Format',
    preview: { bg: '#FFFFFF', color: '#000000' },
    patch: {},
    numberFormat: '$#,##0',
  },
  {
    id: 'percent',
    label: 'Percent',
    category: 'Number Format',
    preview: { bg: '#FFFFFF', color: '#000000' },
    patch: {},
    numberFormat: '0%',
  },
];

const accentSlots = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'] as const;
const accentTints = [
  { pct: '20%', tint: 0.8 },
  { pct: '40%', tint: 0.6 },
  { pct: '60%', tint: 0.4 },
  { pct: '', tint: 0 },
] as const;

export const builtInCellStyles: readonly CellStylePreset[] = Object.freeze(
  getBuiltInCellStyles(defaultWorkbookTheme),
);

export function getBuiltInCellStyles(theme?: WorkbookTheme): readonly CellStylePreset[] {
  const active = theme ?? defaultWorkbookTheme;
  const themed: CellStylePreset[] = [];
  for (const row of accentTints) {
    for (let i = 0; i < accentSlots.length; i++) {
      const slot = accentSlots[i]!;
      const baseHex = active.colors[slot];
      const fillHex = row.tint === 0 ? baseHex : applyThemeTint(baseHex, row.tint);
      const isDark = row.tint === 0;
      const label = row.pct ? `${row.pct} - Accent${i + 1}` : `Accent${i + 1}`;
      themed.push({
        id: row.pct ? `${row.pct.slice(0, -1)}-accent${i + 1}` : `accent${i + 1}`,
        label,
        category: 'Themed Cell Styles',
        preview: {
          bg: `#${fillHex}`,
          color: isDark ? '#FFFFFF' : '#000000',
        },
        patch: {
          fillRgb: fillHex,
          textRgb: isDark ? 'FFFFFF' : '000000',
          bold: undefined,
          italic: undefined,
        },
      });
    }
  }
  const headingBorder = `#${active.colors.accent1}`;
  const headingText = `#${active.colors.dk2}`;
  const resolvedStatic = staticPresets.map<CellStylePreset>(preset => {
    if (preset.id === 'heading1' || preset.id === 'heading2' || preset.id === 'heading3' || preset.id === 'heading4' || preset.id === 'title') {
      return {
        ...preset,
        preview: {
          ...preset.preview,
          color: headingText,
          ...(preset.preview.borderBottom ? { borderBottom: headingBorder } : {}),
        },
        patch: {
          ...preset.patch,
          textRgb: active.colors.dk2,
        },
      };
    }
    if (preset.id === 'total') {
      return {
        ...preset,
        preview: { ...preset.preview, borderTop: headingBorder, borderBottom: headingBorder },
      };
    }
    return preset;
  });
  return [...resolvedStatic.slice(0, 18), ...themed, ...resolvedStatic.slice(18)];
}

export function resolveCellStylePreset(id: string, theme?: WorkbookTheme): CellStylePreset | undefined {
  return getBuiltInCellStyles(theme).find(preset => preset.id === id);
}
