import {
  isValidTableStyle,
  normalizeOoxmlTableStyle,
  resolveTableStylePalette,
  type CustomTableStyle,
  type TableElementFormat,
  type TableStyleId,
} from './table-style';
import { applyThemeTint, defaultWorkbookTheme, type WorkbookTheme } from './theme';

export const pivotStyleElementKeys = [
  'wholeTable',
  'pageFieldLabels',
  'pageFieldValues',
  'firstColumnStripe',
  'secondColumnStripe',
  'firstRowStripe',
  'secondRowStripe',
  'firstColumn',
  'headerRow',
  'totalRow',
  'grandTotalColumn',
  'firstSubtotalRow',
  'secondSubtotalRow',
  'thirdSubtotalRow',
  'firstSubtotalColumn',
  'secondSubtotalColumn',
  'thirdSubtotalColumn',
  'firstRowSubheading',
  'secondRowSubheading',
  'thirdRowSubheading',
  'firstColumnSubheading',
  'secondColumnSubheading',
  'thirdColumnSubheading',
  'blankRow',
] as const;

export type PivotStyleElementKey = (typeof pivotStyleElementKeys)[number];

export const pivotStyleElementLabels: Readonly<Record<PivotStyleElementKey, string>> = Object.freeze({
  wholeTable: 'Whole Table',
  pageFieldLabels: 'Report Filter Labels',
  pageFieldValues: 'Report Filter Values',
  firstColumnStripe: 'First Column Stripe',
  secondColumnStripe: 'Second Column Stripe',
  firstRowStripe: 'First Row Stripe',
  secondRowStripe: 'Second Row Stripe',
  firstColumn: 'First Column',
  headerRow: 'Header Row',
  totalRow: 'Grand Total Row',
  grandTotalColumn: 'Grand Total Column',
  firstSubtotalRow: 'First Subtotal Row',
  secondSubtotalRow: 'Second Subtotal Row',
  thirdSubtotalRow: 'Third Subtotal Row',
  firstSubtotalColumn: 'First Subtotal Column',
  secondSubtotalColumn: 'Second Subtotal Column',
  thirdSubtotalColumn: 'Third Subtotal Column',
  firstRowSubheading: 'First Row Subheading',
  secondRowSubheading: 'Second Row Subheading',
  thirdRowSubheading: 'Third Row Subheading',
  firstColumnSubheading: 'First Column Subheading',
  secondColumnSubheading: 'Second Column Subheading',
  thirdColumnSubheading: 'Third Column Subheading',
  blankRow: 'Blank Row',
});

export type CustomPivotStyleId = `CustomPivotStyle_${string}`;

export interface CustomPivotStyle {
  readonly id: CustomPivotStyleId;
  readonly name: string;
  readonly elements: Readonly<Partial<Record<PivotStyleElementKey, TableElementFormat>>>;
}

export type PivotStyleCategory = 'Light' | 'Medium' | 'Dark';

export type ExcelPivotStyleId =
  | `PivotStyleLight${1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21 | 22 | 23 | 24 | 25 | 26 | 27 | 28}`
  | `PivotStyleMedium${1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21 | 22 | 23 | 24 | 25 | 26 | 27 | 28}`
  | `PivotStyleDark${1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21 | 22 | 23 | 24 | 25 | 26 | 27 | 28}`;

export type PivotStyleId = ExcelPivotStyleId | CustomPivotStyleId | TableStyleId;

export interface PivotStyleSpec {
  readonly id: ExcelPivotStyleId;
  readonly category: PivotStyleCategory;
  readonly index: number;
  readonly label: string;
}

function buildPivotStyleSpecs(): readonly PivotStyleSpec[] {
  const out: PivotStyleSpec[] = [];
  for (const category of ['Light', 'Medium', 'Dark'] as const) {
    for (let i = 1; i <= 28; i++) {
      out.push({
        id: `PivotStyle${category}${i}` as ExcelPivotStyleId,
        category,
        index: i,
        label: `Pivot Style ${category} ${i}`,
      });
    }
  }
  return out;
}

export const excelPivotStyles: readonly PivotStyleSpec[] = buildPivotStyleSpecs();

const excelPivotStyleByLower = new Map<string, ExcelPivotStyleId>(
  excelPivotStyles.map(spec => [spec.id.toLowerCase(), spec.id]),
);

export interface ResolvedPivotStylePalette {
  readonly headerFill?: string;
  readonly headerText?: string;
  readonly rowHeaderFill?: string;
  readonly rowHeaderText?: string;
  readonly subtotalFill?: string;
  readonly subtotalText?: string;
  readonly totalFill?: string;
  readonly totalText?: string;
  readonly bandFill?: string;
  readonly plainFill?: string;
  readonly bodyText?: string;
  readonly accentBorder?: string;
  readonly filterFill?: string;
  readonly filterText?: string;
  readonly hasInnerGrid?: boolean;
  readonly hasHorizontalLines?: boolean;
  readonly dividerColor?: string;
  readonly shadeSingleLevelRowHeaders?: boolean;
}

export function normalizeOoxmlPivotStyle(name: string | undefined): PivotStyleId | undefined {
  if (!name) return undefined;
  const trimmed = name.trim();
  if (!trimmed) return undefined;
  if (trimmed.toLowerCase() === 'none') return 'None';
  const pivotMatch = excelPivotStyleByLower.get(trimmed.toLowerCase());
  if (pivotMatch) return pivotMatch;
  return normalizeOoxmlTableStyle(trimmed);
}

export function isValidPivotStyle(
  style: string,
  customTableStyles?: readonly CustomTableStyle[],
  customPivotStyles?: readonly CustomPivotStyle[],
): style is PivotStyleId {
  if (excelPivotStyleByLower.has(style.toLowerCase()) && /^PivotStyle(Light|Medium|Dark)([1-9]|1\d|2[0-8])$/u.test(style)) {
    return true;
  }
  if (style.startsWith('CustomPivotStyle_')) {
    return Boolean(customPivotStyles?.some(s => s.id === style));
  }
  return isValidTableStyle(style, customTableStyles);
}

function contrastTextRgb(hex: string): string {
  const clean = hex.replace(/^#/u, '');
  if (!/^[0-9a-fA-F]{6}$/u.test(clean)) return '172B4D';
  const r = Number.parseInt(clean.slice(0, 2), 16);
  const g = Number.parseInt(clean.slice(2, 4), 16);
  const b = Number.parseInt(clean.slice(4, 6), 16);
  const luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  return luminance < 145 ? 'FFFFFF' : '172B4D';
}

function slotColorForIndex(colIdx: number, theme: WorkbookTheme): string {
  const c = theme.colors;
  switch (colIdx % 7) {
    case 0: return c.dk1;
    case 1: return c.accent1;
    case 2: return c.accent2;
    case 3: return c.accent3;
    case 4: return c.accent4;
    case 5: return c.accent5;
    default: return c.accent6;
  }
}

export function resolvePivotStylePalette(
  styleId: PivotStyleId,
  theme?: WorkbookTheme,
  customStyles?: readonly CustomTableStyle[],
  customPivotStyles?: readonly CustomPivotStyle[],
): ResolvedPivotStylePalette {
  if (styleId === 'None') return {};

  if (styleId.startsWith('CustomPivotStyle_')) {
    const custom = customPivotStyles?.find(s => s.id === styleId);
    if (!custom) return {};
    const el = custom.elements;
    const headerFill = el.headerRow?.fillRgb ?? el.wholeTable?.fillRgb;
    const headerText = el.headerRow?.textRgb ?? el.wholeTable?.textRgb ?? (headerFill ? contrastTextRgb(headerFill) : undefined);
    const rowHeaderFill = el.firstRowSubheading?.fillRgb ?? el.firstColumn?.fillRgb ?? el.wholeTable?.fillRgb;
    const rowHeaderText = el.firstRowSubheading?.textRgb ?? el.firstColumn?.textRgb ?? el.wholeTable?.textRgb ?? (rowHeaderFill ? contrastTextRgb(rowHeaderFill) : undefined);
    const subtotalFill = el.firstSubtotalRow?.fillRgb ?? el.firstRowSubheading?.fillRgb ?? el.wholeTable?.fillRgb;
    const subtotalText = el.firstSubtotalRow?.textRgb ?? el.firstRowSubheading?.textRgb ?? el.wholeTable?.textRgb ?? (subtotalFill ? contrastTextRgb(subtotalFill) : undefined);
    const totalFill = el.totalRow?.fillRgb ?? el.grandTotalColumn?.fillRgb ?? headerFill;
    const totalText = el.totalRow?.textRgb ?? el.grandTotalColumn?.textRgb ?? (totalFill ? contrastTextRgb(totalFill) : undefined);
    const bandFill = el.firstRowStripe?.fillRgb ?? el.firstColumnStripe?.fillRgb ?? el.wholeTable?.fillRgb;
    const plainFill = el.secondRowStripe?.fillRgb ?? el.wholeTable?.fillRgb;
    const bodyText = el.wholeTable?.textRgb ?? el.secondRowStripe?.textRgb ?? el.firstRowStripe?.textRgb;
    const filterFill = el.pageFieldValues?.fillRgb ?? el.pageFieldLabels?.fillRgb ?? plainFill;
    const filterText = el.pageFieldValues?.textRgb ?? el.pageFieldLabels?.textRgb ?? bodyText;
    const accentBorder = el.headerRow?.borderRgb ?? el.totalRow?.borderRgb ?? el.wholeTable?.borderRgb;
    const hasInnerGrid = Boolean(el.wholeTable?.borderInner);
    const dividerColor = el.wholeTable?.borderRgb ?? accentBorder;
    const shadeSingleLevelRowHeaders = Boolean(el.firstColumn?.fillRgb || el.firstRowSubheading?.fillRgb);
    return {
      ...(headerFill && { headerFill }),
      ...(headerText && { headerText }),
      ...(rowHeaderFill && { rowHeaderFill }),
      ...(rowHeaderText && { rowHeaderText }),
      ...(subtotalFill && { subtotalFill }),
      ...(subtotalText && { subtotalText }),
      ...(totalFill && { totalFill }),
      ...(totalText && { totalText }),
      ...(bandFill && { bandFill }),
      ...(plainFill && { plainFill }),
      ...(bodyText && { bodyText }),
      ...(accentBorder && { accentBorder }),
      ...(filterFill && { filterFill }),
      ...(filterText && { filterText }),
      ...(hasInnerGrid && { hasInnerGrid: true }),
      ...(dividerColor && { dividerColor }),
      ...(shadeSingleLevelRowHeaders && { shadeSingleLevelRowHeaders: true }),
    };
  }

  const match = /^PivotStyle(Light|Medium|Dark)(\d+)$/u.exec(styleId);
  if (!match) {
    const p = resolveTableStylePalette(styleId as TableStyleId, theme, customStyles);
    const subtotalFill = p.strongFill ?? p.bandFill ?? p.plainFill;
    const subtotalText = p.strongText ?? p.bodyText;
    const rowHeaderFill = p.strongFill ?? p.headerFill;
    const rowHeaderText = p.strongText ?? p.headerText;
    const totalFill = p.totalFill ?? p.headerFill;
    const totalText = p.totalText ?? p.headerText;
    const accentBorder = p.borderRgb ?? p.dividerColor;
    const filterFill = p.plainFill ?? p.bandFill;
    return {
      ...(p.headerFill && { headerFill: p.headerFill }),
      ...(p.headerText && { headerText: p.headerText }),
      ...(rowHeaderFill && { rowHeaderFill }),
      ...(rowHeaderText && { rowHeaderText }),
      ...(totalFill && { totalFill }),
      ...(totalText && { totalText }),
      ...(subtotalFill && { subtotalFill }),
      ...(subtotalText && { subtotalText }),
      ...(p.bandFill && { bandFill: p.bandFill }),
      ...(p.plainFill && { plainFill: p.plainFill }),
      ...(p.bodyText && { bodyText: p.bodyText }),
      ...(accentBorder && { accentBorder }),
      ...(filterFill && { filterFill }),
      ...(p.bodyText && { filterText: p.bodyText }),
      ...(p.hasInnerGrid && { hasInnerGrid: true }),
      ...(p.hasHorizontalLines && { hasHorizontalLines: true }),
      ...(p.dividerColor && { dividerColor: p.dividerColor }),
    };
  }

  const activeTheme = theme ?? defaultWorkbookTheme;
  const c = activeTheme.colors;
  const category = match[1] as PivotStyleCategory;
  const idx = Number.parseInt(match[2]!, 10);
  const colIdx = (idx - 1) % 7;
  const slot = slotColorForIndex(colIdx, activeTheme);

  if (category === 'Light') {
    if (idx <= 7) {
      // Light 1–7: white header, body, row labels, and total; accent borders & light tinted band
      const tint = colIdx === 0 ? (idx === 1 ? 'FFFFFF' : 'E7E6E6') : applyThemeTint(slot, 0.8);
      return {
        headerFill: 'FFFFFF',
        headerText: slot,
        rowHeaderFill: 'FFFFFF',
        rowHeaderText: '172B4D',
        subtotalFill: 'FFFFFF',
        subtotalText: '172B4D',
        totalFill: 'FFFFFF',
        totalText: slot,
        bandFill: tint,
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        accentBorder: slot,
        filterFill: tint,
        filterText: '172B4D',
        ...(idx > 1 && { hasHorizontalLines: true, dividerColor: slot }),
      };
    }
    if (idx <= 14) {
      // Light 8–14 (incl. PivotStyleLight14): white header, row labels & grand total with colored borders and accent-tinted body text
      const tint = colIdx === 0 ? 'E7E6E6' : applyThemeTint(slot, 0.8);
      const accentText = colIdx === 0 ? '595959' : applyThemeTint(slot, -0.25);
      return {
        headerFill: 'FFFFFF',
        headerText: '172B4D',
        rowHeaderFill: 'FFFFFF',
        rowHeaderText: accentText,
        subtotalFill: 'FFFFFF',
        subtotalText: '172B4D',
        totalFill: 'FFFFFF',
        totalText: '172B4D',
        bandFill: colIdx === 0 ? 'F2F2F2' : applyThemeTint(slot, 0.9),
        plainFill: 'FFFFFF',
        bodyText: accentText,
        accentBorder: slot,
        filterFill: tint,
        filterText: accentText,
        hasHorizontalLines: true,
        dividerColor: slot,
      };
    }
    if (idx <= 21) {
      // Light 15–21 (incl. Excel default PivotStyleLight16): pastel header & total, white body, no inner grid
      const hdrFill = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.8);
      const band = colIdx === 0 ? 'F2F2F2' : applyThemeTint(slot, 0.9);
      return {
        headerFill: hdrFill,
        headerText: '172B4D',
        rowHeaderFill: hdrFill,
        rowHeaderText: '172B4D',
        subtotalFill: hdrFill,
        subtotalText: '172B4D',
        totalFill: hdrFill,
        totalText: '172B4D',
        bandFill: band,
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        accentBorder: slot,
        filterFill: hdrFill,
        filterText: '172B4D',
      };
    }
    // Light 22–28: white header, total, and body with crisp colored full inner grid
    const band = colIdx === 0 ? 'E7E6E6' : applyThemeTint(slot, 0.85);
    return {
      headerFill: 'FFFFFF',
      headerText: '172B4D',
      rowHeaderFill: band,
      rowHeaderText: '172B4D',
      subtotalFill: band,
      subtotalText: '172B4D',
      totalFill: 'FFFFFF',
      totalText: '172B4D',
      bandFill: band,
      plainFill: 'FFFFFF',
      bodyText: '172B4D',
      accentBorder: slot,
      filterFill: band,
      filterText: '172B4D',
      hasInnerGrid: true,
      dividerColor: slot,
    };
  }

  if (category === 'Medium') {
    if (idx <= 7) {
      // Medium 1–7: solid shaded accent header, medium-light subtotal/row-header, white body & total
      const headerFill = colIdx === 0 ? '7F7F7F' : applyThemeTint(slot, -0.25);
      const subFill = colIdx === 0 ? 'BFBFBF' : applyThemeTint(slot, 0.4);
      const band = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.8);
      return {
        headerFill,
        headerText: 'FFFFFF',
        rowHeaderFill: subFill,
        rowHeaderText: '172B4D',
        subtotalFill: subFill,
        subtotalText: '172B4D',
        totalFill: 'FFFFFF',
        totalText: '172B4D',
        bandFill: band,
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        accentBorder: slot,
        filterFill: band,
        filterText: '172B4D',
        hasHorizontalLines: true,
      };
    }
    if (idx <= 14) {
      // Medium 8–14: solid accent header (always white text matching Excel), light tinted subtotal/row-header, white body & total
      const headerFill = colIdx === 0 ? '7F7F7F' : slot;
      const subFill = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.8);
      const band = colIdx === 0 ? 'E7E6E6' : applyThemeTint(slot, 0.8);
      return {
        headerFill,
        headerText: 'FFFFFF',
        rowHeaderFill: subFill,
        rowHeaderText: '172B4D',
        subtotalFill: subFill,
        subtotalText: '172B4D',
        totalFill: 'FFFFFF',
        totalText: '172B4D',
        bandFill: band,
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        accentBorder: slot,
        filterFill: band,
        filterText: '172B4D',
        hasHorizontalLines: true,
      };
    }
    if (idx <= 21) {
      // Medium 15–21 (incl. PivotStyleMedium16): solid black header & grand total, light accent-tinted body & grid
      const band = colIdx === 0 ? 'BFBFBF' : applyThemeTint(slot, 0.6);
      const plain = colIdx === 0 ? 'FFFFFF' : applyThemeTint(slot, 0.8);
      const divider = colIdx === 0 ? 'BFBFBF' : applyThemeTint(slot, 0.4);
      return {
        headerFill: c.dk1,
        headerText: 'FFFFFF',
        rowHeaderFill: band,
        rowHeaderText: '172B4D',
        subtotalFill: band,
        subtotalText: '172B4D',
        totalFill: c.dk1,
        totalText: 'FFFFFF',
        bandFill: band,
        plainFill: plain,
        bodyText: '172B4D',
        accentBorder: c.dk1,
        filterFill: plain,
        filterText: '172B4D',
        hasInnerGrid: true,
        dividerColor: divider,
        shadeSingleLevelRowHeaders: true,
      };
    }
    // Medium 22–28: soft pastel header & total, deeper subtotal/row-header, pastel body with white grid
    const hdrFill = colIdx === 0 ? 'BFBFBF' : applyThemeTint(slot, 0.6);
    const subFill = colIdx === 0 ? 'A6A6A6' : applyThemeTint(slot, 0.4);
    const band = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.6);
    const plain = colIdx === 0 ? 'E6E6E6' : applyThemeTint(slot, 0.8);
    return {
      headerFill: hdrFill,
      headerText: '172B4D',
      rowHeaderFill: subFill,
      rowHeaderText: '172B4D',
      subtotalFill: subFill,
      subtotalText: '172B4D',
      totalFill: hdrFill,
      totalText: '172B4D',
      bandFill: band,
      plainFill: plain,
      bodyText: '172B4D',
      accentBorder: colIdx === 0 ? '000000' : applyThemeTint(slot, -0.2),
      filterFill: plain,
      filterText: '172B4D',
      hasInnerGrid: true,
      dividerColor: 'FFFFFF',
      shadeSingleLevelRowHeaders: true,
    };
  }

  // Dark 1–28
  if (idx === 1) {
    return {
      headerFill: c.dk1,
      headerText: 'FFFFFF',
      rowHeaderFill: 'D9D9D9',
      rowHeaderText: '172B4D',
      subtotalFill: 'D9D9D9',
      subtotalText: '172B4D',
      totalFill: c.dk1,
      totalText: 'FFFFFF',
      bandFill: '808080',
      plainFill: 'BFBFBF',
      bodyText: '172B4D',
      accentBorder: '404040',
      filterFill: 'D9D9D9',
      filterText: '172B4D',
      hasHorizontalLines: true,
      dividerColor: 'FFFFFF',
      shadeSingleLevelRowHeaders: true,
    };
  }
  if (idx <= 7) {
    // Dark 2–7: dark-shaded accent header & Grand Total row, light-tinted subtotal/row-header, soft tinted body
    const headerFill = applyThemeTint(slot, -0.5);
    const subtotalFill = applyThemeTint(slot, 0.8);
    const plainFill = applyThemeTint(slot, 0.6);
    const bandFill = applyThemeTint(slot, 0.4);
    return {
      headerFill,
      headerText: 'FFFFFF',
      rowHeaderFill: subtotalFill,
      rowHeaderText: '172B4D',
      subtotalFill,
      subtotalText: '172B4D',
      totalFill: headerFill,
      totalText: 'FFFFFF',
      bandFill,
      plainFill,
      bodyText: '172B4D',
      accentBorder: slot,
      filterFill: subtotalFill,
      filterText: '172B4D',
      hasHorizontalLines: true,
      dividerColor: 'FFFFFF',
      shadeSingleLevelRowHeaders: true,
    };
  }
  if (idx <= 14) {
    // Dark 8–14: dark shaded header & total, medium-light subtotal/row-header, soft tinted body, white dividers
    const headerFill = colIdx === 0 ? c.dk1 : applyThemeTint(slot, -0.5);
    const subFill = colIdx === 0 ? 'BFBFBF' : applyThemeTint(slot, 0.6);
    const bandFill = colIdx === 0 ? 'BFBFBF' : applyThemeTint(slot, 0.6);
    const plainFill = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.8);
    return {
      headerFill,
      headerText: 'FFFFFF',
      rowHeaderFill: subFill,
      rowHeaderText: '172B4D',
      subtotalFill: subFill,
      subtotalText: '172B4D',
      totalFill: headerFill,
      totalText: 'FFFFFF',
      bandFill,
      plainFill,
      bodyText: '172B4D',
      accentBorder: slot,
      filterFill: subFill,
      filterText: '172B4D',
      hasHorizontalLines: true,
      dividerColor: 'FFFFFF',
      shadeSingleLevelRowHeaders: true,
    };
  }
  if (idx <= 21) {
    // Dark 15–21: solid rich accent table with white text & white horizontal lines (no inner vertical grid)
    const headerFill = colIdx === 0 ? '404040' : applyThemeTint(slot, -0.25);
    const subFill = colIdx === 0 ? '595959' : applyThemeTint(slot, -0.15);
    const bandFill = colIdx === 0 ? '595959' : applyThemeTint(slot, -0.15);
    const plainFill = colIdx === 0 ? '7F7F7F' : slot;
    return {
      headerFill,
      headerText: 'FFFFFF',
      rowHeaderFill: subFill,
      rowHeaderText: 'FFFFFF',
      subtotalFill: subFill,
      subtotalText: 'FFFFFF',
      totalFill: headerFill,
      totalText: 'FFFFFF',
      bandFill,
      plainFill,
      bodyText: 'FFFFFF',
      accentBorder: slot,
      filterFill: subFill,
      filterText: 'FFFFFF',
      hasHorizontalLines: true,
      dividerColor: 'FFFFFF',
      shadeSingleLevelRowHeaders: true,
    };
  }
  // Dark 22–28: solid rich accent table with white text & white full inner grid
  const headerFill = colIdx === 0 ? '595959' : applyThemeTint(slot, -0.25);
  const subFill = colIdx === 0 ? '595959' : applyThemeTint(slot, -0.2);
  const bandFill = colIdx === 0 ? '666666' : applyThemeTint(slot, -0.15);
  const plainFill = colIdx === 0 ? '7F7F7F' : slot;
  return {
    headerFill,
    headerText: 'FFFFFF',
    rowHeaderFill: subFill,
    rowHeaderText: 'FFFFFF',
    subtotalFill: subFill,
    subtotalText: 'FFFFFF',
    totalFill: headerFill,
    totalText: 'FFFFFF',
    bandFill,
    plainFill,
    bodyText: 'FFFFFF',
    accentBorder: slot,
    filterFill: subFill,
    filterText: 'FFFFFF',
    hasInnerGrid: true,
    dividerColor: 'FFFFFF',
    shadeSingleLevelRowHeaders: true,
  };
}

export function clonePivotStyleToCustom(
  styleId: PivotStyleId,
  newId: CustomPivotStyleId,
  name: string,
  theme?: WorkbookTheme,
  customTableStyles?: readonly CustomTableStyle[],
  customPivotStyles?: readonly CustomPivotStyle[],
): CustomPivotStyle {
  if (styleId.startsWith('CustomPivotStyle_')) {
    const existing = customPivotStyles?.find(s => s.id === styleId);
    if (existing) {
      return {
        id: newId,
        name,
        elements: { ...existing.elements },
      };
    }
  }
  const p = resolvePivotStylePalette(styleId, theme, customTableStyles, customPivotStyles);
  const elements: Partial<Record<PivotStyleElementKey, TableElementFormat>> = {};
  if (p.plainFill || p.bodyText || p.dividerColor || p.hasInnerGrid) {
    elements.wholeTable = {
      ...(p.plainFill && { fillRgb: p.plainFill }),
      ...(p.bodyText && { textRgb: p.bodyText }),
      ...(p.dividerColor && { borderRgb: p.dividerColor }),
      ...(p.hasInnerGrid && { borderInner: true }),
    };
  }
  if (p.headerFill || p.headerText || p.accentBorder) {
    elements.headerRow = {
      ...(p.headerFill && { fillRgb: p.headerFill }),
      ...(p.headerText && { textRgb: p.headerText }),
      ...(p.accentBorder && { borderRgb: p.accentBorder }),
      bold: true,
    };
  }
  if (p.totalFill || p.totalText || p.accentBorder) {
    elements.totalRow = {
      ...(p.totalFill && { fillRgb: p.totalFill }),
      ...(p.totalText && { textRgb: p.totalText }),
      ...(p.accentBorder && { borderRgb: p.accentBorder }),
      bold: true,
    };
    elements.grandTotalColumn = {
      ...(p.totalFill && { fillRgb: p.totalFill }),
      ...(p.totalText && { textRgb: p.totalText }),
      bold: true,
    };
  }
  if (p.subtotalFill || p.subtotalText) {
    elements.firstSubtotalRow = {
      ...(p.subtotalFill && { fillRgb: p.subtotalFill }),
      ...(p.subtotalText && { textRgb: p.subtotalText }),
      bold: true,
    };
  }
  if (p.rowHeaderFill || p.rowHeaderText) {
    elements.firstRowSubheading = {
      ...(p.rowHeaderFill && { fillRgb: p.rowHeaderFill }),
      ...(p.rowHeaderText && { textRgb: p.rowHeaderText }),
      bold: true,
    };
  }
  if (p.bandFill) {
    elements.firstRowStripe = { fillRgb: p.bandFill, stripeSize: 1 };
  }
  if (p.filterFill || p.filterText) {
    elements.pageFieldLabels = {
      ...(p.filterFill && { fillRgb: p.filterFill }),
      ...(p.filterText && { textRgb: p.filterText }),
      bold: true,
    };
    elements.pageFieldValues = {
      ...(p.filterFill && { fillRgb: p.filterFill }),
      ...(p.filterText && { textRgb: p.filterText }),
    };
  }
  return { id: newId, name, elements };
}
